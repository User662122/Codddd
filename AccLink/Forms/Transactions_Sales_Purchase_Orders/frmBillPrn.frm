VERSION 5.00
Begin VB.Form frmBillPrn
   Caption         =   "frmBillPrn"
   Begin VB.CommandButton cmd_304
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin MSComctlLib.ProgressBar prg_328
   End
   Begin MSComctlLib.ProgressBar prg_330
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmBillPrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBillPrn (Forms/Transactions_Sales_Purchase_Orders/frmBillPrn.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 21)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a6 As Variant
Private mField_a8 As Variant
Private mField_aa As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b2 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_1145670()
    Dim rs_1c As ADODB.Recordset
    mField_7c = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_348.Value & "' " & "order by bt,vchno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_348.Value & "' " & "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_1c.RecordCount) Then
        rs_1c.MoveLast
    End If
End Sub

Private Sub PrintReport_11463f0()
    Dim rs_40 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_2c As String
    Dim sVar_30 As String
    Dim vVar_1a4 As Variant
    Dim vVar_2c As Variant
    Dim vVar_70 As Variant
    gCon.Execute "delete * from TmpSelectionVchNo"
    mField_ac = "Bill.rpt"
    If mField_74.RecordCount > 0 Then
        mField_ac = Trim(mField_74!prog_name) & ".rpt"
        mField_b2 = mField_74!no_1
    Else
    End If
    Set rs_40 = New ADODB.Recordset
    mField_7c = ctl_348.Value
    rs_40.Open ctl_348.Value, gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_40.RecordCount) Then
        If "" <> rs_40!report_name Then
            mField_ac = Trim(rs_40!report_name) & ".rpt"
        End If
    End If
    CrystalReport1.DataFiles(0) = CrystalReport1
    If "PU" = rs_40!bt Then
        CrystalReport1.ReportFileName = Trim(rs_40!report_name) & ".rpt"
    Else
        CrystalReport1.ReportFileName = App.Path
    End If
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & gDbPassword
    CrystalReport1.Value = vVar_70
    CrystalReport1.Value = gCompAdr2
    CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", 2) & gCompCity & "'"
    CrystalReport1.Value = CStr(0xdfb74900)
    CrystalReport1.Value = vVar_2c
    CrystalReport1.Destination = 0
    Do
        mField_7c = CrystalReport1.Value
        CrystalReport1.Value = vVar_1a4
        CrystalReport1.DataFiles(0) = vVar_1a4
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = vVar_1a4 & gDbPassword
    Loop
    CrystalReport1.Action = 1
    mField_7c = IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & ctl_348.Value & "' " & _
        "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & "order by bt,vchno"
    Set rs_40 = New ADODB.Recordset
    sVar_2c = 0x53d04c
    Call GetPrintSetup()
    Me = 0x53d04c
    sVar_2c = 0x554164
    Call GetPrintSetup()
    Me = vVar_2c
    Do
        If mField_74!no_1 <= 101 Then
            sVar_30 = 0
            Call Proc_009bcfb0()
            sVar_30 = 0
            Call Proc_009afd90()
            sVar_30 = 0
            Call Proc_009cd920()
        Else
            sVar_30 = 0
            Call Proc_009f7980()
            sVar_30 = 0
            Call Proc_009ec210()
            sVar_30 = 0
            Call Proc_009ab800()
            sVar_30 = 0
            Call Proc_009c5720()
            sVar_30 = "PROFORMA INVOICE"
            Call Proc_009afd90()
            sVar_30 = "PROFORMA INVOICE"
            Call Proc_009afd90()
            sVar_30 = 0
            Call Proc_009cd920()
            sVar_30 = 0
            Call Proc_009f7980()
            sVar_30 = 0
            Call Proc_009ec210()
            sVar_30 = 0
            Call Proc_009e3830()
        End If
    Loop
    Call Proc_00999cc0()
    sSqlQuery = "Select * from TranType WHERE BT = '"
    sSqlQuery = "Select * from pth "
    sSqlQuery = "where bt = '"
End Sub

Private Sub QueryData_114a000()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    Set rs_1c = New ADODB.Recordset
    mField_7c = "select * from control " & "where series = 'BILL' "
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from control " & "where series = 'BILL' ", gCon, adOpenDynamic, adLockOptimistic
    mField_ac = "Bill.rpt"
    If Not (rs_1c.RecordCount) Then
        mField_ac = Trim(rs_1c!prog_name) & ".rpt"
        mField_b2 = rs_1c!no_1
    End If
    cbo_no_1.Text = Trim(rs_1c!prog_name) & ".rpt"
    mField_7c = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,vchno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub QueryData_114ac40()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_14 As String
    Dim vVar_14 As Variant
    Dim vVar_240 As Variant
    mField_7c = "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & _
        "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_7c = "Select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where bt = '" & _
        IIf(0, "PU", "SL") & "' " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & _
        ctl_340.Value & "' and '" & ctl_344.Value & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name "
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select a.*,b.name,b.hsn_code " & "from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & _
        "' " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & _
        "' and '" & ctl_344.Value & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name ", gCon, adOpenDynamic, adLockOptimistic
    mField_7c = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & _
        ctl_344.Value & "' " & "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & _
        ctl_344.Value & "' " & "  and a.addons = b.addons " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    Do
        mField_7c = "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' "
        Call OpenRecordset(mField_68, "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' ")
        mField_7c = "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' "
        Call OpenRecordset(mField_6c, "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' ")
        If Not (mField_6c.RecordCount) Then
            mField_aa = 65535
        Else
        End If
        mField_a8 = 1
        Do
            If mField_6c.RecordCount <= 10 Then
                mField_a8 = 1
            End If
        Loop
        mField_7c = "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and tran_type = '" & ctl_348.Value & "' " & "  and vchno = '" & rs_20!VchNo & "' " & _
            "order by bt,vchno"
        Set rs_20 = New ADODB.Recordset
        rs_20.Open "Select * from infrem " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and tran_type = '" & ctl_348.Value & "' " & "  and vchno = '" & rs_20!VchNo & "' " & _
            "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
        Do
            Do
                If Not rs_20.EOF Then
                    mField_98 = "PU"
                End If
            Loop
        Loop
        rs_20.Find "vchno = '" & "PU" & "'"
        Do
            If rs_20!VchNo = rs_20!VchNo Then
                mField_84 = rs_20!Name
                Call Proc_00705520()
                mField_84 = vVar_14
                sVar_14 = "#####0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_84 = vVar_240
                sVar_14 = "######0.000"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_84 = vVar_240
                sVar_14 = "########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_84 = vVar_240
                rs_20.MoveNext
            End If
        Loop
        If 0 > rs_20!goodamt Then
            mField_84 = ""
            Call Proc_00705520()
            mField_84 = rs_20!VchNo
            mField_84 = ""
            sVar_14 = "########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_84 = vVar_240
        End If
        If Not (mField_6c.RecordCount) Then
            rs_20.Find "vchno = '" & rs_20!VchNo & "'"
            Do
                If Not rs_20.EOF Then
                    mField_84 = ""
                    Call Proc_00705520()
                    mField_84 = vVar_14
                    sVar_14 = "##0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_84 = rs_20!Type & " " & rs_20!uom & 0x506834
                    sVar_14 = "########0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_84 = vVar_240
                End If
            Loop
        End If
        mField_84 = ""
        Call Proc_00705520()
        mField_84 = vVar_240
        mField_84 = ""
        sVar_14 = "########0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_84 = vVar_240
        rs_20.MoveNext
    Loop
End Sub

Private Sub Proc_0114e4e0()
    Dim vVar_11c As Variant
    Dim vVar_14 As Variant
    mField_84 = mField_68!Name
    Call Proc_00705520()
    mField_84 = vVar_11c
    mField_84 = IIf(mField_aa, mField_6c!address_1, "")
    Call Proc_00705520()
    mField_84 = vVar_11c
    mField_84 = IIf(mField_aa, mField_6c!address_2, "")
    Call Proc_00705520()
    mField_84 = vVar_14
    mField_84 = IIf(mField_aa, mField_6c!address_3, "")
    Call Proc_00705520()
    mField_84 = vVar_11c
    mField_84 = IIf(mField_aa, mField_6c!City, "")
    Call Proc_00705520()
    mField_84 = "ReMark-1  " & mField_4
    mField_84 = IIf(mField_aa, mField_6c!State, "") & " " & IIf(mField_aa, mField_6c!Pin, "")
    Call Proc_00705520()
    mField_84 = "ReMark-2  " & mField_8
End Sub

Public Sub Process_Pro(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant)
    Dim rs_74 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_1c As String
    Dim vVar_f8 As Variant
    mField_7c = "delete from billprn"
    mField_7c = "delete from billprnH"
    mField_7c = "select * from billprn " & "order by bt,tran_type,vchno"
    Call OpenRecordset(mField_48, "select * from billprn " & "order by bt,tran_type,vchno")
    mField_7c = "select * from billprnH " & "order by bt,tran_type,vchno"
    Call OpenRecordset(mField_4c, "select * from billprnH " & "order by bt,tran_type,vchno")
    If "" = Trim(pArg5) Then
        mField_7c = "Select * from pth " & "where bt = '" & pArg4 & "' " & "  and tran_type = '" & pArg1 & _
            "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "order by bt,vchno"
    Else
        mField_7c = "Select * from pth a " & "where a.bt = '" & pArg4 & "' " & "  and a.tran_type = '" & _
            pArg1 & "' " & "  and a.vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
            "  and a.acc_code in (" & pArg5 & ") "
        If "" <> Trim(pArg6) Then
            If "" = Trim(pArg7) Then
                MsgBox "Please Enter To Date", 0
            End If
            mField_7c = "Select * from pth a " & "where a.bt = '" & pArg4 & "' " & "  and a.tran_type = '" & _
                pArg1 & "' " & "  and a.vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
                "  and a.acc_code in (" & pArg5 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & _
                pArg6 & "' and '" & pArg7 & "' "
        End If
        mField_7c = "Select * from pth a " & "where a.bt = '" & pArg4 & "' " & "  and a.tran_type = '" & _
            pArg1 & "' " & "  and a.vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
            "  and a.acc_code in (" & pArg5 & ") " & "  and format(a.vchdate,'yyyymmdd') between '" & pArg6 & _
            "' and '" & pArg7 & "' " & "order by a.bt,a.vchno"
    End If
    Set rs_74 = New ADODB.Recordset
    mField_7c = "Select a.*,b.name,b.hsn_code from ptl a, item b " & "where bt = '" & pArg4 & "' " & _
        "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
        "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
    Set rs_74 = New ADODB.Recordset
    mField_7c = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & pArg4 & "' " & _
        "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
        "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_74 = New ADODB.Recordset
    mField_7c = "Select a.*,b.name from pthl1 a, addons1 b " & "where bt = '" & pArg4 & "' " & _
        "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
        "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_74 = New ADODB.Recordset
    Do
        mField_7c = "Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( '" & _
            "Please Enter To Date" & "', '" & "','" & vVar_f8 & "')"
        mField_7c = "select * from infrem " & "where bt = '" & pArg4 & "' " & "  and tran_type = '" & pArg1 & _
            "' " & "  and vchno = '" & "' " & "order by remCode"
        Set rs_74 = New ADODB.Recordset
        Do
            Call OpenRecordset(mField_5c, "select * from infrem " & "where bt = '" & pArg4 & "' " & _
                "  and tran_type = '" & pArg1 & "' " & "  and vchno = '" & "' " & "order by remCode")
            mField_7c = "Select per, amount,name,exc_inc from ptll " & _
                " left join Addons on ptll.Addons = Addons.Addons " & " where bt = '" & pArg4 & "' " & _
                "  and tran_type = '" & pArg1 & "' " & "  and vchno = '" & "' " & "  and Line_no = " & _
                "Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( '" & "Please Enter To Date" & _
                "', '" & "','" & "  order by line"
            Set rs_74 = New ADODB.Recordset
            Do
                If "GVAT" = 0 Then
                Else
                    If "Discount" = 0 Then
                        sVar_1c = "- Discount"
                    End If
                End If
            Loop
        Loop
    Loop
    sSqlQuery = "delete * from TmpSelectionVchNo"
End Sub

Private Sub PrintReport_1159f90()
    Dim rs_1c As ADODB.Recordset
    mField_7c = "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_348.ReportFileName = "tran_type"
End Sub

Private Sub DeleteRecord_115a4a0()
    Dim rs_24 As ADODB.Recordset
    gCon.BeginTrans
    mField_7c = "delete from TEMPCHALLAN1"
    gCon.Execute "delete from TEMPCHALLAN1"
    mField_7c = "delete from TEMPCHALLAN2"
    gCon.Execute "delete from TEMPCHALLAN2"
    mField_7c = "select * from TEMPCHALLAN1 order by bt,tran_type,vchno"
    Set rs_24 = New ADODB.Recordset
    If rs_24.State = 1 Then
        rs_24.Close
    End If
    rs_24.Open "select * from TEMPCHALLAN1 order by bt,tran_type,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_7c = "select * from TEMPCHALLAN2 " & "order by bt,id_no"
    Set rs_24 = New ADODB.Recordset
    If rs_24.State = 1 Then
        rs_24.Close
    End If
    rs_24.Open "select * from TEMPCHALLAN2 " & "order by bt,id_no", gCon, adOpenDynamic, adLockOptimistic
    mField_7c = "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & _
        "order by bt,vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & "' and '" & ctl_344.Value & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_7c = "Select a.*,b.name,b.hsn_code from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & _
        "' " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & _
        "' and '" & ctl_344.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select a.*,b.name,b.hsn_code from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & _
        "' " & "  and a.tran_type = '" & ctl_348.Value & "' " & "  and vchno between '" & ctl_340.Value & _
        "' and '" & ctl_344.Value & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name ", gCon, adOpenDynamic, adLockOptimistic
    Do
        rs_24.AddNew
        rs_24!bt = rs_24!bt
        rs_24!VchNo = rs_24!VchNo
        rs_24!tran_type = rs_24!tran_type
        rs_24!id_no = rs_24!id_no
        rs_24!acc_code = rs_24!acc_code
        rs_24!ItemName = rs_24!Name
        rs_24!broker = rs_24!agentcode
        mField_7c = "Select * from takadet " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and tran_type = '" & ctl_348.Value & "' " & "  and vchno='" & rs_24!VchNo & " " & _
            "order by bt,vchno"
        Set rs_24 = New ADODB.Recordset
        Do
            If Not rs_24.EOF Then
                If 1 <> 13 Then
                    If 1 = 25 Then
                        mField_7c = "select * from tempchallan2"
                    Else
                    End If
                End If
            End If
        Loop
    Loop
    rs_24!totPcs = rs_24
    rs_24.Update
    gCon.CommitTrans
End Sub

Private Sub QueryData_115d7a0()
    mField_7c = "Select * from accmst " & _
        "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04') " & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mField_78, "Select * from accmst " & _
        "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51' or acc_type = '03' or acc_type = '04') " & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name")
    ctl_33c.WindowTitle = 0
    ctl_33c.Value = 0
    ctl_33c.Value = 3200
    ctl_33c.Value = 0
    Do
        If Not mField_78.EOF Then
            ctl_33c.WindowTitle = ctl_33c.WindowTitle
            ctl_33c.Value = mField_78!acc_code
            ctl_33c.Value = mField_78!Name
            ctl_33c.Value = ""
            mField_78.MoveNext
        End If
    Loop
End Sub
