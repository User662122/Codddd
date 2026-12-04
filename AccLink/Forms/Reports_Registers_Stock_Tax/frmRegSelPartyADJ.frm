VERSION 5.00
Begin VB.Form frmRegSelPartyADJ
   Caption         =   "frmRegSelPartyADJ"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.CheckBox chk_318
   End
   Begin Crystal.CrystalReport CrystalReport_320
   End
   Begin Crystal.CrystalReport CrystalReport_328
   End
End
Attribute VB_Name = "frmRegSelPartyADJ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSelPartyADJ (Forms/Reports_Registers_Stock_Tax/frmRegSelPartyADJ.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_100 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_52 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_66 As Variant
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
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_a2f980(ByRef pArg1 As Variant)
    Dim rs_28 As ADODB.Recordset
    Dim sVar_24 As String
    Dim vVar_c0 As Variant
    If pArg1 = 3 Then
    Else
        mField_52 = 1
    End If
    mField_4c = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mField_4c = "select * from ldr1"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from ldr1", gCon, adOpenDynamic, adLockOptimistic
    mField_4c = "delete from ldr2"
    gCon.Execute "delete from ldr2"
    mField_4c = "select * from ldr2"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from ldr2", gCon, adOpenDynamic, adLockOptimistic
    Do
        rs_28.AddNew
        rs_28!acc_code = Right(ctl_31c.Value, 10)
        rs_28!sr_no = rs_28
        rs_28.Update
    Loop
    rs_28.Requery
    CrystalReport_328.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_328.Value = gConStr
    CrystalReport_328.UserName = "admin"
    CrystalReport_328.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_328.ReportFileName = App.Path & "\Reports\PartyWiseAdjSum.rpt"
    If mField_54 = "Purchase" Then
        CrystalReport_328.SelectionFormula = "{PayHist.BT2} = 'PU' " & "and {PayHist.VchDate} in date(" & _
            Format(gVar_189314c.Value, "yyyy,m,d") & ") to date (" & Format(gVar_189314c.Value, "yyyy,m,d") & _
            ") " & "and {EFF.Acc_Code2} = {AccMst2.Acc_code} " & "and right({AccMst.Name},5) <> '(EXC)'"
        CrystalReport_328.Value = vVar_c0
    Else
        CrystalReport_328.SelectionFormula = (((((("{PayHist.BT2} = 'SL' " & _
            "and {PayHist.VchDate} in date(" + Format(ctl_324.Text, "yyyy,m,d")) + ") to date (") + Format(CrystalReport_320.Text, "yyyy,m,d")) + ") ") + "and {EFF.Acc_Code2} = {AccMst2.Acc_code} ") + "and right({AccMst.Name},5) <> '(EXC)'")
        CrystalReport_328.Value = vVar_c0
    End If
    sVar_24 = "'"
    Call Proc_007171b0()
    CrystalReport_328.Action = 1
End Sub

Private Sub QueryData_a31490()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_7c As Variant
    Dim vVar_84 As Variant
    Call Proc_00703b80()
    CrystalReport_320.Text = vVar_7c
    mField_54 = gDefaultTranType
    mField_4c = "select * from Item order by name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from Item order by name", gCon, adOpenDynamic, adLockOptimistic
    If gDefaultTranType = "Purchase" Then
        If gDefaultTranType = "Purchase" Then
            mField_4c = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name")
        Else
            mField_4c = gDefaultTranType & " Register Printing" & Me & _
                "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name"
            Call OpenRecordset(mRsAux, gDefaultTranType & " Register Printing" & Me & _
                "  and (acc_type = '01' or acc_type = '51') " & "  and sys_flag <> 'Y' " & "order by name")
        End If
    End If
    If gDefaultTranType = "CashBank" Then
        mField_4c = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_31c.WindowTitle = 1
        ctl_31c.Value = "ALL CASH / BANK"
        Do
            ctl_31c.WindowTitle = ctl_31c.WindowTitle
            ctl_31c.Value = mRsAux!Name
            ctl_31c.Value = 0x4f66c0
            mRsAux.MoveNext
        Loop
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_4c = "Select * from trantype order by bt,name"
    Else
        "where bt = '".Value = vVar_84
        gVar_18935bc.Value = 4
        "' ".Value = "Select * from trantype "
        "order by bt,name".Value = "Select * from trantype order by bt,name"
        mField_4c = gVar_18935bc
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open gVar_18935bc, gCon, adOpenDynamic, adLockOptimistic
    ctl_31c.WindowTitle = 1
    ctl_31c.Value = "ALL BOOK"
    ctl_31c.WindowTitle = 1
    mSql = 1
    Do
        If rs_2c!bt <> "" Then
            ctl_31c.WindowTitle = ctl_31c.WindowTitle
            ctl_31c.Value = rs_2c!bt
            If "SL" = rs_2c!bt Then
                ctl_31c.Value = "SALES"
            End If
            If "PU" = rs_2c!bt Then
                ctl_31c.Value = "PURCHASE"
            End If
            If "RE" = rs_2c!bt Then
                ctl_31c.Value = "RECEIPT"
            End If
            If "PA" = rs_2c!bt Then
                ctl_31c.Value = "PAYMENT"
            End If
            If "JV" = rs_2c!bt Then
                ctl_31c.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_2c!bt Then
                ctl_31c.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_2c!bt Then
                ctl_31c.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_2c!bt Then
                ctl_31c.Value = "CASH/BANK"
            End If
            ctl_31c.WindowTitle = ctl_31c.WindowTitle
            ctl_31c.Value = rs_2c!bt
            ctl_31c.Value = ("     " + rs_2c!Name)
        Else
            ctl_31c.WindowTitle = ctl_31c.Value
            ctl_31c.Value = rs_2c!bt
            ctl_31c.Value = ("     " + rs_2c!Name)
        End If
        ctl_31c.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mSql = rs_2c
    Loop
    ctl_31c.Value = 0
    ctl_31c.Value = 3525
    ctl_31c.Value = 0
End Sub

Private Sub Proc_00a359e0()
    Dim vVar_110 As Variant
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    mRsAux.MoveFirst
    Do
        If Not mRsAux.EOF Then
            mRsAux.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_110) & vVar_24, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmRegSelPartyADJ", "Proc_00a359e0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_a36450()
    Dim sVar_68 As String
    Dim sVar_6c As String
    Dim sVar_70 As String
    Dim sVar_74 As String
    Dim sVar_78 As String
    Dim sVar_7c As String
    Dim sVar_84 As String
    Dim vVar_68 As Variant
    sVar_68 = "'"
    Call GetPrintSetup()
    mField_5c = vVar_68
    sVar_68 = 0
    mField_4c = "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_48, "select f.name,b.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "order by f.name,c.name,d.vchdate,d.vchno")
    Do
        Do
            Do
                If ctl_324.Text & 0x502c98 & (0 And ctl_324.Text = ctl_324.Text) = ctl_324.Text Then
                    sVar_68 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_70 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_78 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_84 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_68 = 0
                End If
            Loop
            sVar_6c = "####0.000"
            Call Proc_00705fd0()
            sVar_74 = "####0.000"
            Call Proc_00705fd0()
            sVar_7c = "#######0.00"
            Call Proc_00705fd0()
            sVar_68 = 0
        Loop
        sVar_6c = "####0.000"
        Call Proc_00705fd0()
        sVar_74 = "####0.000"
        Call Proc_00705fd0()
        sVar_7c = "#######0.00"
        Call Proc_00705fd0()
        sVar_68 = 0
    Loop
    sVar_68 = "####0.000"
    Call Proc_00705fd0()
    sVar_70 = "####0.000"
    Call Proc_00705fd0()
    sVar_78 = "#######0.00"
    Call Proc_00705fd0()
    mField_4c = "select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "group By f.name,c.name"
    Call OpenRecordset(mField_48, "select f.name,c.name as nameI,sum(b.tran_nos) as tran_nos,sum(b.tran_qty) as tran_qty,sum(b.value) as Pvalue " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f, ldr1 g " & _
        "where a.itemcode = b.itemcode " & "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & _
        "  and b.tran_type = d.tran_type " & "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & _
        "  and b.tran_type = e.tran_type " & "  and g.acc_code = f.acc_code " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "group By f.name,c.name")
    Do
        Do
            If ctl_324.Value = ctl_324.Value Then
                sVar_68 = "####0.000"
                Call Proc_00705fd0()
                sVar_70 = "####0.000"
                Call Proc_00705fd0()
                sVar_7c = "#######0.00"
                Call Proc_00705fd0()
                sVar_68 = 0
            End If
        Loop
        sVar_68 = "####0.000"
        Call Proc_00705fd0()
        sVar_70 = "####0.000"
        Call Proc_00705fd0()
        sVar_78 = "#######0.00"
        Call Proc_00705fd0()
        sVar_68 = 0
    Loop
    sVar_68 = "####0.000"
    Call Proc_00705fd0()
    sVar_70 = "####0.000"
    Call Proc_00705fd0()
    sVar_78 = "#######0.00"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_a3ae00()
    Dim sVar_4c As String
    Dim sVar_50 As String
    Dim sVar_54 As String
    Dim sVar_5c As String
    Dim sVar_60 As String
    Dim vVar_4c As Variant
    sVar_4c = "'"
    Call GetPrintSetup()
    mField_5c = vVar_4c
    sVar_4c = 0x4f2078
    mField_4c = "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno"
    Call OpenRecordset(mField_48, "select a.itemcode,c.name as nameI,d.vchdate,e.shortname,d.vchno,f.name,b.tran_nos,b.tran_qty,b.unit_rate,b.value as Pvalue,d.netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Text, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Text, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "order by c.name,d.vchdate,d.vchno")
    Do
        If Not mField_48.EOF Then
            Do
                If mField_48!NameI = mField_48!itemcode Then
                    sVar_4c = "####0.000"
                    Call Proc_00705fd0()
                    sVar_54 = "####0.000"
                    Call Proc_00705fd0()
                    sVar_60 = "#######0.00"
                    Call Proc_00705fd0()
                    sVar_4c = 0x4f2078
                    mField_48.MoveNext
                End If
            Loop
        End If
        sVar_4c = "####0.000"
        Call Proc_00705fd0()
        sVar_54 = "####0.000"
        Call Proc_00705fd0()
        sVar_5c = "#######0.00"
        Call Proc_00705fd0()
        sVar_4c = 0x4f2078
    Loop
    sVar_4c = "####0.000"
    Call Proc_00705fd0()
    sVar_54 = "####0.000"
    Call Proc_00705fd0()
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
    Me = "select c.name as nameI,sum(d.netamt) as netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Value, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "group By c.name"
    Call OpenRecordset(mField_48, "select c.name as nameI,sum(d.netamt) as netamt " & _
        "from ldr2 a, ptl b, item c, pth d, trantype e, accmst f " & "where a.itemcode = b.itemcode " & _
        "  and a.itemcode = c.itemcode " & "  and b.bt = d.bt " & "  and b.tran_type = d.tran_type " & _
        "  and b.vchno = d.vchno " & "  and b.bt = e.bt " & "  and b.tran_type = e.tran_type " & _
        "  and d.acc_code = f.acc_code " & "  and b.tran_type in (" & gVar_18935b0 & ") " & _
        "  and d.VchDate >= cdate('" & Format(ctl_324.Value, "dd-MMM-yyyy") & " " & _
        "  and d.VchDate <= cdate('" & Format(CrystalReport_320.Value, "dd-MMM-yyyy") & " " & _
        "  and d.bt = '" & gVar_18935bc & "' " & "group By c.name")
    Do
        If Not mField_48.EOF Then
            sVar_50 = "#######0.00"
            Call Proc_00705fd0()
            sVar_4c = 0x4f2078
            mField_48.MoveNext
        End If
    Loop
    sVar_4c = "#######0.00"
    Call Proc_00705fd0()
End Sub
