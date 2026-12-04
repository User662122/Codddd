VERSION 5.00
Begin VB.Form frmSaleYarn
   Caption         =   "frmSaleYarn"
   Begin VB.ComboBox cbo_narration
   End
   Begin VB.ComboBox cbo_LabAmt
   End
   Begin VB.ComboBox cbo_Rate
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.ComboBox cbo_itemcode
   End
   Begin VB.Label lbl_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_saldocno
   End
   Begin VB.ComboBox cbo_serialno
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.ComboBox cbo_32c
   End
   Begin VB.ComboBox cbo_330
   End
   Begin VB.TextBox txt_338
   End
   Begin VB.TextBox txt_33c
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.TextBox txt_344
   End
   Begin VB.TextBox txt_348
   End
   Begin VB.TextBox txt_TotGrsWgt
   End
   Begin VB.TextBox txt_TotTareWgt
   End
   Begin VB.TextBox txt_TotNetWgt
   End
   Begin VB.TextBox txt_totPcs
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmSaleYarn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSaleYarn (Forms/Transactions_Sales_Purchase_Orders/frmSaleYarn.frm)
' SQL/ADO Procs : 17 (Total Procedures in Binary: 41)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_8e As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b86d30()
    If ctl_380.Value = "" Then
        mRs.MoveFirst
        Call Proc_0070dd40(ctl_384, 0)
    End If
End Sub

Private Sub Proc_00b87040()
    Dim vVar_70 As Variant
    If 1 <> 0 Then
        MsgBox "Gross Weight cannot be blank", 64, "Gross Message"
    Else
        If mField_8e = -1 Then
            CrystalReport1.Value = cbo_328.Text
            CrystalReport1.Value = Format(Val(cbo_32c.Text), "#####0.000")
            CrystalReport1.Value = Format(Val(cbo_330.Text), "#####0.000")
            CrystalReport1.Value = Format(Val(cbo_310.Text), "#####0.000")
            CrystalReport1.Value = CStr(Val(cbo_31c.Text))
            CrystalReport1.Value = txt_344.Text
            CrystalReport1.Value = txt_340.Text
            CrystalReport1.Value = txt_33c.Text
            CrystalReport1.Value = vVar_70
        Else
            CrystalReport1.WindowTitle = CrystalReport1.WindowTitle
            CrystalReport1.Value = cbo_328.Text
            CrystalReport1.Value = Format(Val(cbo_32c.Text), "#####0.000")
            CrystalReport1.Value = Format(Val(cbo_330.Text), "#####0.000")
            CrystalReport1.Value = Format(Val(cbo_310.Text), "#####0.000")
            CrystalReport1.Value = CStr(Val(cbo_31c.Text))
            CrystalReport1.Value = txt_344.Text
            CrystalReport1.Value = txt_340.Text
            CrystalReport1.Value = txt_33c.Text
        End If
        cbo_328.Text = ""
        cbo_32c.Text = ""
        cbo_330.Text = ""
        cbo_310.Text = ""
        cbo_31c.Text = ""
        cbo_328.AddItem CrystalReport1
    End If
End Sub

Private Sub PrintReport_b888d0()
    If mField_a8 = "INQ." Then
        ctl_39c.DataFiles(0) = gDataPath & "Accurate.mdb"
        ctl_39c.ReportFileName = App.Path & "\Reports\BillYarn.rpt"
        ctl_39c.UserName = "Admin"
        ctl_39c.Password = Chr(10) & "honda757acc"
        ctl_39c.SelectionFormula = "{SalMst.SalDocNo}  = " & cbo_saldocno.Text & " "
        ctl_39c.WindowState = 2
        ctl_39c.Destination = 0
        ctl_39c.Action = 1
    Else
        MsgBox "First save this bill then print it", 64, "Print Message"
    End If
End Sub

Private Sub PrintReport_b89220()
    CrystalReport1.SelectionFormula = 4
    mField_8c = CrystalReport1
End Sub

Private Sub PrintReport_b894a0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If 0x1893150 = pArg1 Then
        If "CBOITEM" = UCase(0) Then
            mField_44.MoveFirst
            mSql.Find "acc_code = '" & ctl_394!acc_code_sl & "'"
            If Not mSql.EOF Then
                If "CBOCUST" = UCase(mSql) Then
                    MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                    If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                        mSql.Requery
                        mRsTemp.Requery
                        ctl_390.ReportFileName = "Acc_Code"
                    Else
                        If "CBOITEM" = UCase("name = '" & ctl_394.Value) Then
                            MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                            mField_44.Requery
                        Else
                            MsgBox "Do You Want To Add New Color Master ?", 36, "Selection"
                            mField_4c.Requery
                        End If
                        ctl_38c.ReportFileName = "ColorNo"
                        If pArg2 = 4 Then
                            Call Proc_007074d0()
                        End If
                        mField_74.MoveFirst
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub PrintReport_b8ab10()
    Dim rs_24 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_a0 As Variant
    Call Proc_00703b80()
    mField_9c = ""
    mField_78 = "select * from control where prog_name = 'LBRCHG_Y' "
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from control where prog_name = 'LBRCHG_Y' ", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_24.RecordCount) Then
        mField_78 = "select * from addons " & "where addons = " & CStr(rs_24!no_1)
        Set rs_24 = New ADODB.Recordset
        rs_24.Open "select * from addons " & "where addons = " & _
            CStr(rs_24!no_1), gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_24.RecordCount) Then
            mField_9c = rs_24!acc_code_sl
        End If
    End If
    mField_78 = "select * from control"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from control", gCon, adOpenDynamic, adLockOptimistic
    mField_78 = "Select * from accmst " & "order by name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accmst " & "order by name", gCon, adOpenDynamic, adLockOptimistic
    mField_78 = "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from PTH " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_78 = "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from PTL " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_78 = "Select * from inf " & "where bt = 'SL' " & "  and id_no < '9000000000' " & _
        "order by bt,tran_type,vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from inf " & "where bt = 'SL' " & "  and id_no < '9000000000' " & _
        "order by bt,tran_type,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_78 = "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from eff " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_78 = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from accbom " & "order by compon_code,parent_code", gCon, adOpenDynamic, adLockOptimistic
    mField_78 = "select * from ItemTrn " & "where bt = 'SL' " & "  and tran_type = '01' " & _
        "order by doc_no,tran_type"
    Call OpenRecordset(mField_48, "select * from ItemTrn " & "where bt = 'SL' " & "  and tran_type = '01' " & _
        "order by doc_no,tran_type")
    mField_78 = "select * from SalMst order by saldocdate,serialno,saldocno"
    Call OpenRecordset(mRs, "select * from SalMst order by saldocdate,serialno,saldocno")
    mField_78 = "select * from SalDet order by SalDocNo,SrNo"
    Call OpenRecordset(mRsCheck, "select * from SalDet order by SalDocNo,SrNo")
    mField_78 = "select * from ColorMst order by ColorNo"
    Call OpenRecordset(mField_4c, "select * from ColorMst order by ColorNo")
    ctl_38c.ReportFileName = "ColorNo"
    mField_78 = "select * from Item order by Name"
    Call OpenRecordset(mField_44, "select * from Item order by Name")
    ctl_394.ReportFileName = "ItemCode"
    mField_78 = "select * from AccMst where (Acc_type = '01' or Acc_type = '51') order by Name"
    Call OpenRecordset(mRsTemp, "select * from AccMst where (Acc_type = '01' or Acc_type = '51') order by Name")
    ctl_390.ReportFileName = "Acc_Code"
    mField_a8 = "INQ."
    If Not (mRs.RecordCount) Then
        mRs.MoveLast
    End If
    CrystalReport1.WindowTitle = 1
    Call Proc_00705630()
    CrystalReport1.Value = vVar_a0
    If Not mRs.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub AddRecord_b8c8d0()
    Dim rs_74 As ADODB.Recordset
    Dim sVar_20 As String
    Dim sVar_24 As String
    Dim sVar_38 As String
    Dim sVar_3c As String
    Dim sVar_48 As String
    Dim sVar_4c As String
    If "" = Trim(mField_9c) Then
        If cbo_LabAmt <> 0 Then
            MsgBox "Labour A/c Not Defind In Control 'LBRCHG_Y'", 64, "Message"
        End If
    End If
    gCon.BeginTrans
    Set rs_74 = New ADODB.Recordset
    rs_74.Open "Select * from SalDet where SalDocNo = " & CStr(Val(cbo_saldocno.Text)) & _
        " ", gCon, adOpenKeyset, adLockOptimistic
    Do
        If rs_74.RecordCount Then
            gCon.Execute "Update RecDet Set Sal_GrsWgt = Sal_GrsWgt - " & CStr(Val(rs_74!GrsWgt)) & _
                ", Sal_TareWgt = Sal_TareWgt - " & CStr(Val(rs_74!TareWgt)) & ", Sal_NetWgt = Sal_NetWgt - " & _
                CStr(Val(rs_74!NetWgt)) & " ,Sal_Pcs = Sal_Pcs - " & CStr(Val(rs_74!qty)) & " " & _
                "where RecDocNo = " & CrystalReport1.Value & " and  SrNo = " & CrystalReport1.Value & " "
            rs_74.MoveNext
        End If
    Loop
    Do
        If CrystalReport1.Value <> "RecDocNo" Then
            gCon.Execute "Update RecDet Set Sal_GrsWgt =Sal_GrsWgt +  " & CrystalReport1.Value & _
                ", Sal_TareWgt =Sal_TareWgt +  " & CrystalReport1.Value & ", Sal_NetWgt = Sal_NetWgt + " & _
                CrystalReport1.Value & " ,Sal_Pcs = Sal_Pcs + " & CrystalReport1.Value & ",RecDocNo= " & _
                CrystalReport1.Value & " where RecDocNo = " & CrystalReport1.Value & "  and SrNo = " & _
                CrystalReport1.Value & " "
        End If
    Loop
    mRs!uid = mField_ac
    mRs!saldocno = cbo_saldocno.Text
    mRs!SalDocDate = ctl_388.Text
    mRs!acc_code = ctl_390.Value
    mRs!serialno = CStr(Val(cbo_serialno.Text))
    mField_44.MoveFirst
    mField_44.Find "ItemCode = " & ctl_394.Value
    mRs!itemcode = ctl_394.Value
    mRs!0x51c4dc = CStr(Val(cbo_itemcode.Text))
    mRs!ColorNo = ctl_38c.Value
    mRs!TotGrsWgt = CStr(Val(txt_TotGrsWgt.Text))
    mRs!TotTareWgt = CStr(Val(txt_TotTareWgt.Text))
    mRs!TotNetWgt = CStr(Val(txt_TotNetWgt.Text))
    mRs!totPcs = CStr(Val(txt_totPcs.Text))
    mRs!Rate = CStr(Val(cbo_Rate.Text))
    mRs!0x4f8ea4 = CStr(Val(txt_348.Text))
    mRs!LabAmt = CStr(Val(cbo_LabAmt.Text))
    mRs!NetAmt = CStr(Val(txt_338.Text))
    mRs!narration = cbo_narration.Text
    mRs.Update
    gCon.Execute "Delete * from SalDet " & "where SalDocNo = " & cbo_saldocno.Text & " "
    Do
        mRsCheck.AddNew
        mRsCheck!uid = mField_ac
        mRsCheck!saldocno = CStr(Val(Trim(cbo_saldocno)))
        mRsCheck!SalDocDate = ctl_388.Text
        mRsCheck!SRNO = mField_7c
        mRsCheck!lotno = CrystalReport1.Value
        mRsCheck!GrsWgt = CrystalReport1.Value
        mRsCheck!TareWgt = CrystalReport1.Value
        mRsCheck!NetWgt = CrystalReport1.Value
        mRsCheck!qty = CrystalReport1.Value
        If CrystalReport1.Value <> "RecDocNo" Then
            mRsCheck!recdocno = CrystalReport1.Value
        End If
        If CrystalReport1.Value <> "RecDocDate" Then
            mRsCheck!RecDocDate = Date
        End If
        If CrystalReport1.Value <> "Rec_SrNo" Then
            mRsCheck!Rec_SrNo = CrystalReport1.Value
        End If
        mRsCheck.Update
    Loop
    mField_74.MoveFirst
    mField_74.Find "prog_Name = 'SL'"
    mField_74!no_1 = (mField_74!no_1 + 1)
    mField_74.Update
    mField_78 = "select * from pthl " & "where bt = 'SL' " & "  and id_no = '" & _
        Format((mField_74!no_1 + 1), "0000000000") & "'"
    Set rs_74 = New ADODB.Recordset
    rs_74.Open "select * from pthl " & "where bt = 'SL' " & "  and id_no = '" & _
        Format((mField_74!no_1 + 1), "0000000000") & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_60.AddNew
    mField_60!uid = mField_ac
    mField_60!bt = "SL"
    mField_60!id_no = Format((mField_74!no_1 + 1), "0000000000")
    mField_60!VchNo = cbo_saldocno.Text
    mField_60!vchdate = ctl_388.Text
    mField_60!refno = CStr(Val(cbo_serialno.Text))
    mField_60!refdate = ctl_388.Text
    mField_60!acc_code = ctl_390.Value
    mField_60!goodamt = CStr(Val(txt_348.Text))
    mField_60!AddAmt = Val(cbo_LabAmt.Text)
    mField_60!lessamt = 0
    mField_60!NetAmt = CStr(Val(txt_338.Text))
    mField_60!tran_type = "02"
    mField_60!PayMode = "-"
    mField_60!tran_qty = mRs!TotNetWgt
    mField_60!tran_nos = mRs!totPcs
    mField_60.Update
    rs_74.AddNew
    rs_74!uid = mField_ac
    rs_74!bt = "SL"
    rs_74!id_no = Format((mField_74!no_1 + 1), "0000000000")
    rs_74!VchNo = cbo_saldocno.Text
    rs_74!Type = 0x4f9a8c
    rs_74!addons = mField_a0
    rs_74!uom = 0
    rs_74!amount = Val(cbo_LabAmt.Text)
    rs_74!acc_code = mField_9c
    rs_74!tran_type = "02"
    rs_74.Update
    mField_54.AddNew
    mField_54!uid = mField_ac
    mField_54!bt = "SL"
    mField_54!id_no = Format((mField_74!no_1 + 1), "0000000000")
    mField_54!VchNo = cbo_saldocno.Text
    mField_54!vchdate = ctl_388.Text
    mField_54!refdate = ctl_388.Text
    mField_54!refno = CStr(Val(cbo_serialno.Text))
    mField_54!acc_code = ctl_390.Value
    mField_54!Naration = cbo_itemcode.Text
    mField_54!tran_type = "02"
    mField_54!entry_date = cbo_itemcode.Text
    mField_54!userid = 0
    mField_54!tran_amt = CStr(Val(txt_338.Text))
    mField_54!dbcr = "C"
    mField_54.Update
    sVar_48 = "02"
    sVar_38 = "C"
    sVar_20 = "SL"
    Call PostLedgerVoucher()
    mField_78 = "select * from billhist " & "where bt = 'SL' " & "  and tran_type = '01' " & _
        "  and vchno = '" & cbo_saldocno.Text & "'"
    Call OpenRecordset(mField_6c, "select * from billhist " & "where bt = 'SL' " & "  and tran_type = '01' " & _
        "  and vchno = '" & cbo_saldocno.Text & "'")
    If Not (mField_6c.RecordCount) Then
        mField_6c.AddNew
    End If
    mField_6c!uid = mField_ac
    mField_6c!bt = "SL"
    mField_6c!id_no = Format((mField_74!no_1 + 1), "0000000000")
    mField_6c!VchNo = cbo_saldocno.Text
    mField_6c!vchdate = ctl_388.Text
    mField_6c!refno = CStr(Val(cbo_serialno.Text))
    mField_6c!refdate = ctl_388.Text
    mField_6c!acc_code = ctl_390.Value
    mField_6c!tran_amt = Val(txt_338.Text)
    mField_6c!tran_type = "02"
    mField_6c.Update
    mField_68.AddNew
    mField_68!uid = mField_ac
    mField_68!bt = "SL"
    mField_68!id_no = Format((mField_74!no_1 + 1), "0000000000")
    mField_68!VchNo = cbo_saldocno.Text
    mField_68!itemcode = ctl_394.Value
    mField_68!UNIT = mField_44!unit_code
    mField_68!tran_qty = Val(txt_TotNetWgt.Text)
    mField_68!tran_nos = Val(txt_totPcs.Text)
    mField_68!pcs = Val(txt_TotNetWgt.Text)
    mField_68!rate_per = 0x4f8dd4
    mField_68!unit_rate = Val(cbo_Rate.Text)
    mField_68!Value = txt_348
    mField_68!acc_code = mField_44!acc_code_sl
    mField_68!tran_type = "02"
    mField_68!OTHER_AMT = 0
    mField_68!other_rate = 0
    mField_68!gross_qty = Val(txt_TotNetWgt.Text)
    mField_68!Naration = ""
    mField_68.Update
    mField_44.MoveFirst
    mField_44.Find "itemcode = " & ctl_394.Value
    mField_48.AddNew
    mField_48!uid = mField_ac
    mField_48!id_no = Format((mField_74!no_1 + 1), "0000000000")
    mField_48!itemcode = ctl_394.Value
    mField_48!bt = "SL"
    mField_48!tran_type = "02"
    mField_48!tran_date = Date
    mField_48!doc_no = cbo_saldocno.Text
    mField_48!doc_date = ctl_388.Text
    mField_48!acc_code = mField_44!acc_code_sl
    mField_48!old_bal = mField_44!cl_st
    mField_48!tran_qty = Val(txt_TotNetWgt.Text)
    mField_48!new_bal = (mField_44!cl_st - Val(txt_TotNetWgt.Text))
    mField_48.Update
    mField_44!cl_st = (mField_44!cl_st - Val(txt_TotNetWgt.Text))
    mField_44!QtyMtrClStock = (mField_44!QtyMtrClStock - Val(txt_TotNetWgt.Text))
    mField_44!qtymtrpur = (mField_44!qtymtrpur - Val(txt_TotNetWgt.Text))
    mField_44!QtyPcsClStock = (mField_44!QtyPcsClStock - Val(txt_totPcs.Text))
    mField_44!qtypcspur = (mField_44!qtypcspur - Val(txt_totPcs.Text))
    mField_44.Update
    sVar_4c = "02"
    sVar_3c = "D"
    sVar_24 = "SL"
    Call PostLedgerVoucher()
    sVar_48 = "02"
    sVar_38 = "D"
    sVar_24 = "SL"
    Call PostLedgerVoucher()
    gCon.CommitTrans
    mField_78 = "select * from SalDet order by SalDocNo,SrNo"
    Call OpenRecordset(0, "select * from SalDet order by SalDocNo,SrNo")
End Sub

Private Sub Proc_00b970a0()
    Dim sVar_18 As String
    Dim vVar_8c As Variant
    Call Proc_00705d30()
    If mRs.RecordCount <= 0 Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    cbo_saldocno.Text = mRs!saldocno
    cbo_serialno.Text = mRs!serialno
    cbo_itemcode.Text = mRs.Fields(0x51c4dc)
    cbo_narration.Text = mRs!narration
    txt_TotGrsWgt.Text = Format(mRs!TotGrsWgt, "#####0.000")
    txt_TotTareWgt.Text = Format(mRs!TotTareWgt, "#####0.000")
    txt_TotNetWgt.Text = Format(mRs!TotNetWgt, "#####0.000")
    txt_totPcs.Text = mRs!totPcs
    cbo_Rate.Text = mRs!Rate
    txt_348.Text = mRs.Fields(0x4f8ea4)
    cbo_LabAmt.Text = mRs!LabAmt
    CrystalReport1.WindowTitle = 1
    Do
        If Not mRsCheck.EOF Then
            If txt_338!saldocno = mRs!NetAmt Then
                CrystalReport1.WindowTitle = CrystalReport1.WindowTitle
                CrystalReport1.Value = mRsCheck!lotno
                CrystalReport1.Value = Format(mRsCheck!GrsWgt, "#####0.000")
                CrystalReport1.Value = Format(mRsCheck!TareWgt, "#####0.000")
                CrystalReport1.Value = Format(mRsCheck!NetWgt, "#####0.000")
                CrystalReport1.Value = mRsCheck!qty
                CrystalReport1.Value = mRsCheck!recdocno
                CrystalReport1.Value = mRsCheck!RecDocDate
                CrystalReport1.Value = mRsCheck!Rec_SrNo
            End If
            mRsCheck.MoveNext
        End If
    Loop
    CrystalReport1.Value = vVar_8c
    Call Proc_00707b50()
End Sub

Private Sub Proc_00b99c60()
    Dim sVar_14 As String
    Dim vVar_48 As Variant
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_a8 = 0x4f52a8
    Call Proc_00705630()
    txt_TotGrsWgt.Text = ""
    txt_TotTareWgt.Text = ""
    txt_TotNetWgt.Text = ""
    txt_totPcs.Text = ""
    CrystalReport1.Value = vVar_48
    mField_74.MoveFirst
    mField_74.Find "Prog_Name = '" & "SalDocNo" & "'"
    cbo_saldocno.Text = (mField_74!No_1 + 1)
End Sub

Private Sub DeleteRecord_b9a3b0()
    Dim rs_70 As ADODB.Recordset
    MsgBox "Do You Want To Delete Current Record", 36, "Delete Message"
    If MsgBox "Do You Want To Delete Current Record", 36, "Delete Message" = 7 Then
        gCon.BeginTrans
        Set rs_70 = New ADODB.Recordset
        rs_70.Open "Select * from SalDet where SalDocNo = " & CStr(Val(cbo_saldocno.Text)) & _
            " ", gCon, adOpenKeyset, adLockOptimistic
        Do
            If rs_70.RecordCount Then
                gCon.Execute "Update RecDet Set Sal_GrsWgt = Sal_GrsWgt - " & CStr(Val(rs_70!GrsWgt)) & _
                    ", Sal_TareWgt = Sal_TareWgt - " & CStr(Val(rs_70!TareWgt)) & _
                    ", Sal_NetWgt = Sal_NetWgt - " & CStr(Val(rs_70!NetWgt)) & " ,Sal_Pcs = Sal_Pcs - " & _
                    CStr(Val(rs_70!qty)) & " " & "where RecDocNo = " & CrystalReport1.Value & _
                    " and  SrNo = " & CrystalReport1.Value & " "
                rs_70.MoveNext
            End If
        Loop
    End If
    gCon.Execute "Delete * from SalDet " & "where SalDocNo = " & cbo_saldocno.Text & " "
    mRs.Delete
    mField_74.MoveFirst
    Call Proc_00705d30()
    mField_a8 = "INQ."
End Sub

Private Sub Proc_00b9b820()
    Dim vVar_1c As Variant
    mField_a8 = "INQ."
    Call Proc_00705630()
    CrystalReport1.Value = vVar_1c
    Call Proc_0070dd40(ctl_384, 0)
End Sub

Private Sub SaveRecord_b9b9c0()
    Dim vVar_74 As Variant
    Dim vVar_b4 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            MsgBox "Zero Bill Amount ... Can't Save", 64, "Save Message"
            If "" = Trim(cbo_saldocno) Then
                MsgBox "Sale Document No cannot be blank", 64, "Save Message"
                cbo_saldocno.AddItem vVar_b4
                Do
                    Do
                        If ctl_390.Value <> "" Then
                            MsgBox ctl_390.Value, 64, "Save Message"
                        Else
                            If ctl_394.Value <> "" Then
                                MsgBox ctl_394.Value, 64, "Save Message"
                            Else
                                If ctl_38c.Value <> "" Then
                                    MsgBox ctl_38c.Value, 64, "Save Message"
                                Else
                                    mField_78 = "select * from SalMst where SalDocNo = " & cbo_saldocno.Text
                                    Call OpenRecordset(mRsAux, "select * from SalMst where SalDocNo = " & _
                                        cbo_saldocno.Text)
                                    mField_74.Find "Prog_Name = '" & "SalDocNo" & "'"
                                    mField_74!No_1 = (mField_74!No_1 + 1)
                                    mField_74.Update
                                    mField_a8 = "INQ."
                                    Call Proc_00705630()
                                    CrystalReport1.Value = vVar_74
                                    mField_a8 = "INQ."
                                    mRs.MoveLast
                                    Call Proc_0070dd40(ctl_384, 0)
                                    MsgBox mField_74!No_1, 64, (mField_74!No_1 + 1)
                                End If
                            End If
                        End If
                    Loop
                Loop
            End If
        End If
    End If
End Sub

Private Sub Proc_00b9c950()
    mField_a8 = "INQ."
    mRs.MoveFirst
    mField_a8 = "INQ."
    mRs.MoveLast
End Sub

Private Sub Proc_00b9cce0()
    mRsCheck.MoveFirst
End Sub

Private Sub Proc_00b9d090()
    If CrystalReport1.WindowTitle <> 2 Then
        CrystalReport1.WindowTitle = 1
    Else
    End If
End Sub

Private Sub Proc_00b9eb60()
    CrystalReport1.WindowTitle = 1
End Sub

Private Sub QueryData_b9f5d0()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_104 As Variant
    Dim vVar_e4 As Variant
    mField_78 = "select * from inf " & "where bt = 'SL' " & "  and tran_type = '01' " & "  and vchno = '" & _
        Trim(Format(0, "#########0")) & "' "
    Set rs_28 = New ADODB.Recordset
    mField_78 = "select * from eff " & "where bt = '" & "' " & "  and id_no = '" & "select * from inf " & _
        "where bt = 'SL' " & "  and tran_type = '01' " & "  and vchno = '" & Trim(Format(0, "#########0")) & _
        "' "
    Set rs_28 = New ADODB.Recordset
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    mField_78 = vVar_104
    mField_78 = "'"
    mField_78 = "select * from ItemTrn " & "where bt = '" & "' " & "  and doc_no = '" & _
        ((0 + ("acc_code = '" - 0)) - "select * from eff " & "where bt = '" & "' " & "  and id_no = '") & _
        "' " & "  and tran_type = '" & vVar_e4 & "' " & "order by doc_no,tran_type"
    Call OpenRecordset(mField_48, "select * from ItemTrn " & "where bt = '" & "' " & "  and doc_no = '" & _
        ((0 + ("acc_code = '" - 0)) - "select * from eff " & "where bt = '" & "' " & "  and id_no = '") & _
        "' " & "  and tran_type = '" & vVar_e4 & "' " & "order by doc_no,tran_type")
    sSqlQuery = "delete * from billhist "
    sSqlQuery = "delete * from pthl "
End Sub
