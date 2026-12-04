VERSION 5.00
Begin VB.Form frmMillReceiptReg
   Caption         =   "frmMillReceiptReg"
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
Attribute VB_Name = "frmMillReceiptReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMillReceiptReg (Forms/Reports_Registers_Stock_Tax/frmMillReceiptReg.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 12)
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
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_916000()
    Dim sVar_28 As String
    Dim vVar_e4 As Variant
    Dim vVar_f4 As Variant
    gCon.Execute "delete from ldr1"
    mField_4c = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mField_4c = "select * from ldr1"
    Call OpenRecordset(mRsTemp, "select * from ldr1")
    Do
        If gVar_1893458 <= gVar_1893458 Then
            If ctl_324.Value <> "Y" Then
                mRsTemp.AddNew
                mRsTemp!acc_code = ctl_324.Value
                mRsTemp.Update
            End If
            mField_60 = -552
        End If
    Loop
    mField_4c = "delete from ldr2"
    gCon.Execute "delete from ldr2"
    mField_4c = "select * from ldr2"
    Call OpenRecordset(mField_44, "select * from ldr2")
    Do
        If 2 <= 2 Then
            If ctl_328.Value <> "Y" Then
                mField_44.AddNew
                mField_44!itemcode = ctl_328.Value
                mField_44.Update
            End If
            mField_60 = -548
        End If
    Loop
    mRsTemp.Requery
    mField_44.Requery
    CrystalReport_334.DataFiles(0) = gDataPath & "Accurate.mdb"
    MsgBox "DisplayOnly Receipt No. Wise Summary ?", 36, "Confirmation"
    CrystalReport_334.ReportFileName = App.Path & "\Reports\ITEMWISERECEIPT.rpt"
    CrystalReport_334.Value = gConStr
    CrystalReport_334.UserName = "admin"
    CrystalReport_334.Password = App.Path & "\Reports\ITEMWISERECEIPT.rpt" & gDbPassword
    CrystalReport_334.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_334.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_334.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport_334.Value = "mJobdisp = " & CStr(0)
    mField_4c = " and {receiptMst.tran_type} = '" & mField_64 & "' "
    CrystalReport_334.Value = vVar_e4
    mField_4c = CrystalReport_334 & mField_68 & "' "
    CrystalReport_334.Value = vVar_f4
    CrystalReport_334.SelectionFormula = "{receiptMst.receiptdocDate} in date(" & _
        Format(ctl_330.Text, "yyyy,mm,dd") & ") to date(" & Format(CrystalReport_32c.Text, "yyyy,mm,dd") & _
        ") " & CrystalReport_334 & mField_68 & "' "
    sVar_28 = &H50E9E4
    Call Proc_007171b0()
    CrystalReport_334.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_918090()
    Dim vVar_58 As Variant
    Call Proc_00703b80()
    CrystalReport_32c.Text = vVar_58
    mField_4c = "select * from control"
    Call OpenRecordset(mField_48, "select * from control")
    mField_64 = ""
    mField_68 = ""
    mField_48.MoveFirst
    mField_48.Find "prog_name = 'RECTRNEMB'"
    If Not mField_48.EOF Then
        mField_68 = Trim(mField_48!Series)
    End If
    mField_48.MoveFirst
    mField_48.Find "prog_name = 'RECTRNTYPE'"
    If Not mField_48.EOF Then
        mField_64 = Trim(mField_48!Series)
    Else
    End If
    mField_4c = "select * from AccMst " & "where Acc_type = '52' " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from AccMst " & "where Acc_type = '52' " & "order by name", gCon)
    mField_4c = "select * from Item order by name"
    Call OpenRecordsetCon(mRsCheck, "select * from Item order by name", gCon)
End Sub

Private Sub QueryData_918640()
    Dim rs_2c As ADODB.Recordset
    Dim sVar_20 As String
    Dim vVar_20 As Variant
    Dim vVar_354 As Variant
    mField_4c = "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & _
        "from receiptmst a, item b, accmst c, issuemst d ,receiptdet e " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport_32c.Text, "yyyymmdd") & "' " & "  and e.issuedocno = d.issuedocno " & _
        "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & _
        IIf(16392, 0, mField_68) & "' " & "  and d.tran_type = '" & IIf(8, "02", "01") & "' " & _
        "  and a.tran_type = e.tran_type " & "  and a.receiptdocno = e.receiptdocno  " & _
        "order by a.receiptdocno"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & _
        "from receiptmst a, item b, accmst c, issuemst d ,receiptdet e " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport_32c.Text, "yyyymmdd") & "' " & "  and e.issuedocno = d.issuedocno " & _
        "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & _
        IIf(16392, 0, mField_68) & "' " & "  and d.tran_type = '" & IIf(8, "02", "01") & "' " & _
        "  and a.tran_type = e.tran_type " & "  and a.receiptdocno = e.receiptdocno  " & _
        "order by a.receiptdocno", gCon, adOpenDynamic, adLockOptimistic
    Call OpenRecordset(rs_2c, "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & _
        "from receiptmst a, item b, accmst c, issuemst d ,receiptdet e " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport_32c.Text, "yyyymmdd") & "' " & "  and e.issuedocno = d.issuedocno " & _
        "  and a.itemcode = b.itemcode " & "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & _
        IIf(16392, 0, mField_68) & "' " & "  and d.tran_type = '" & IIf(8, "02", "01") & "' " & _
        "  and a.tran_type = e.tran_type " & "  and a.receiptdocno = e.receiptdocno  " & _
        "order by a.receiptdocno")
    sVar_20 = &H50E9E4
    Call GetPrintSetup()
    mSql = vVar_20
    Do
        If Not rs_2c.EOF Then
            mField_54 = Format(rs_2c!ReceiptDocno, "######0")
            Call Proc_00705520()
            mField_54 = vVar_20
            Call Proc_00705520()
            mField_54 = vVar_20
            Call Proc_00705520()
            mField_54 = vVar_20
            Call Proc_00705520()
            mField_54 = vVar_20
            sVar_20 = "#####0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_354
            sVar_20 = "####0"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_354
            sVar_20 = "#######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_354
            rs_2c.MoveNext
        End If
    Loop
    mField_4c = "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & _
        "from receiptmst a, item b, accmst c, issuemst d, receiptdet e " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & _
        "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & _
        "  and e.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & _
        "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(mField_68, mField_64, mField_68) & _
        "' " & "  and d.tran_type = '" & IIf("02", "02", "01") & "' " & "  and a.tran_type = e.tran_type " & _
        "  and a.receiptdocno = e.receiptdocno  " & "order by c.name,a.receiptdocno"
    Call OpenRecordset(rs_2c, "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & _
        "from receiptmst a, item b, accmst c, issuemst d, receiptdet e " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & _
        "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & _
        "  and e.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & _
        "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(mField_68, mField_64, mField_68) & _
        "' " & "  and d.tran_type = '" & IIf("02", "02", "01") & "' " & "  and a.tran_type = e.tran_type " & _
        "  and a.receiptdocno = e.receiptdocno  " & "order by c.name,a.receiptdocno")
    sVar_20 = &H50E9E4
    Call GetPrintSetup()
    mSql = vVar_20
    Do
        mField_54 = Format(rs_2c!ReceiptDocno, "######0")
        Call Proc_00705520()
        mField_54 = vVar_20
        Call Proc_00705520()
        mField_54 = vVar_20
        Call Proc_00705520()
        mField_54 = vVar_20
        sVar_20 = "#####0.000"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_54 = vVar_354
        sVar_20 = "####0"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_54 = vVar_354
        sVar_20 = "#######0.000"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_54 = vVar_354
        rs_2c.MoveNext
    Loop
    mField_4c = "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & _
        "from receiptmst a, item b, accmst c, issuemst d, receiptdet e " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & _
        Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "' and '" & _
        Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "' " & _
        "  and e.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & _
        "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(mField_68, mField_64, mField_68) & _
        "' " & "  and d.tran_type = '" & IIf("02", "02", "01") & "' " & "  and a.tran_type = e.tran_type " & _
        "  and a.receiptdocno = e.receiptdocno  " & "order by b.name,a.receiptdocno"
    Call OpenRecordset(rs_2c, "select a.*,d.lotno as lotno1,b.name as itemname,c.name as millname " & _
        "from receiptmst a, item b, accmst c, issuemst d, receiptdet e " & _
        "where format(a.receiptdocdate,'yyyymmdd') between '" & _
        Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "' and '" & _
        Format(rs_2c!millname <> rs_2c!millname.Value, "yyyymmdd") & "' " & _
        "  and e.issuedocno = d.issuedocno " & "  and a.itemcode = b.itemcode " & _
        "  and d.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(mField_68, mField_64, mField_68) & _
        "' " & "  and d.tran_type = '" & IIf("02", "02", "01") & "' " & "  and a.tran_type = e.tran_type " & _
        "  and a.receiptdocno = e.receiptdocno  " & "order by b.name,a.receiptdocno")
    sVar_20 = &H50E9E4
    Call GetPrintSetup()
    mSql = vVar_20
    Do
        If Not rs_2c.EOF Then
            mField_54 = Format(rs_2c!ReceiptDocno, "######0")
            Call Proc_00705520()
            mField_54 = vVar_20
            Call Proc_00705520()
            mField_54 = vVar_20
            Call Proc_00705520()
            mField_54 = vVar_20
            sVar_20 = "#####0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_354
            sVar_20 = "####0"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_354
            sVar_20 = "#######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_54 = vVar_354
            rs_2c.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_0091d0b0()
    ctl_328.WindowTitle = 0
    ctl_328.Value = 0
    ctl_328.Value = 3200
    ctl_328.Value = 0
    Do
        If Not mRsCheck.EOF Then
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = mRsCheck!itemcode
            ctl_328.Value = mRsCheck!Name
            ctl_328.Value = ""
            mRsCheck.MoveNext
        End If
    Loop
    ctl_324.WindowTitle = 0
    ctl_324.Value = 0
    ctl_324.Value = 3200
    ctl_324.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = mRsAux!acc_code
            ctl_324.Value = mRsAux!Name
            ctl_324.Value = ""
            mRsAux.MoveNext
        End If
    Loop
End Sub
