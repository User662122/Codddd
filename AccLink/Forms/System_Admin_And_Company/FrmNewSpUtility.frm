VERSION 5.00
Begin VB.Form FrmNewSpUtility
   Caption         =   "FrmNewSpUtility"
   Begin VB.TextBox txt_uid
   End
End
Attribute VB_Name = "FrmNewSpUtility"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmNewSpUtility (Forms/System_Admin_And_Company/FrmNewSpUtility.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 25)
' =============================================================================

Private mField_100 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_11ddad0()
    Dim sVar_20 As String
    Dim sVar_24 As String
    mRsAux = "select a.*,b.name from accbom a, accmst b " & _
        "where a.parent_code not in (select acc_code from accmst ) " & _
        "  and a.compon_code = b.acc_code and a.parent_code <> 'A000000000' " & "order by b.name"
    Call OpenRecordset(mRs, "select a.*,b.name from accbom a, accmst b " & _
        "where a.parent_code not in (select acc_code from accmst ) " & _
        "  and a.compon_code = b.acc_code and a.parent_code <> 'A000000000' " & "order by b.name")
    If mRs.RecordCount <= 0 Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
        sVar_24 = 0
        sVar_20 = 0
        Call ExportGridToExcel()
    End If
End Sub

Private Sub DeleteRecord_11deac0()
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    mRsAux = "Select * from PayHist Where Disc_amt > 0"
    Set rs_18 = New ADODB.Recordset
    mRsAux = "Select * from BillHist"
    Set rs_20 = New ADODB.Recordset
    mRsAux = "Select * from Inf"
    Set rs_14 = New ADODB.Recordset
    mRsAux = "Select * from JvXref"
    Set rs_1c = New ADODB.Recordset
    Set rs_18 = New ADODB.Recordset
    Do
        Do
            Set rs_18 = New ADODB.Recordset
            Set rs_20 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_20 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_20 = New ADODB.Recordset
            MsgBox "Record not found from billhist", 0
            Set rs_20 = New ADODB.Recordset
            Set rs_14 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_14 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            Set rs_14 = New ADODB.Recordset
            MsgBox "Record not found from inf", 0
            Set rs_14 = New ADODB.Recordset
            Set rs_18 = New ADODB.Recordset
            rs_18!disc_amt = 0
            Set rs_18 = New ADODB.Recordset
        Loop
    Loop
    mRsAux = "delete from jvxref"
    mRsAux = "delete from inf where Bt = 'JV' and Tran_type = '00'"
    mRsAux = "delete from EFF where Bt = 'JV' and Tran_type = '00'"
    MsgBox "Process Over", 0
End Sub

Private Sub QueryData_11e0160()
    Me = "Update TRANTYPE SET dispacc = 0 where dispacc <> 0"
    gCon.Execute "Update TRANTYPE SET dispacc = 0 where dispacc <> 0"
    Me = "Update TRANTYPE SET paymod = 0 where paymod <> 0"
    gCon.Execute "Update TRANTYPE SET paymod = 0 where paymod <> 0"
End Sub

Private Sub Proc_011e03b0()
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim vVar_5c As Variant
    Dim vVar_6c As Variant
    Dim vVar_7c As Variant
    Dim vVar_ac As Variant
    Dim vVar_ec As Variant
    Me = "select bt,vchno,tran_type,sum(iif(dbcr = 'D',tran_amt,0)) as DAMT,sum(iif(dbcr = 'C',tran_amt,0)) as CAMT " & _
        "from eff " & "where (bt = 'PU' or bt = 'SL') " & "group by bt,vchno,tran_type " & _
        "having sum(iif(dbcr = 'D',tran_amt,0)) <> sum(iif(dbcr = 'C',tran_amt,0))"
    Set rs_18 = New ADODB.Recordset
    Do
        If Not (vVar_ac = vVar_ac) Then
            If vVar_7c = vVar_6c Then
                If vVar_7c <> vVar_6c Then
                    mRsAux = "select * from eff " & "where bt = '" & vVar_5c & "' " & "  and vchno = '" & _
                        vVar_ac & "' " & "  and tran_type = '" & vVar_ec & "' " & "  and dbcr = 'C' " & _
                        "order by tran_amt desc"
                    Set rs_1c = New ADODB.Recordset
                End If
            End If
            If ("select * from eff " & "where bt = '" - vVar_5c) = "select * from eff " & "where bt = '" Then
                If ("select * from eff " & "where bt = '" - vVar_5c) <> "select * from eff " & "where bt = '" Then
                    mRsAux = "select * from eff " & "where bt = '" & vVar_5c & "' " & "  and vchno = '" & _
                        vVar_ac & "' " & "  and tran_type = '" & vVar_ec & "' " & "  and dbcr = 'D' " & _
                        "order by tran_amt desc"
                    Set rs_1c = New ADODB.Recordset
                End If
            End If
        End If
    Loop
End Sub

Private Sub SaveRecord_11e1fe0()
    Dim rs_1c As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    MsgBox "Start ", 36, "Confirmation"
    If MsgBox "Start ", 36, "Confirmation" = 7 Then
        mRsAux = "select * from payhist"
        Call OpenRecordset(rs_20, "select * from payhist")
        Do
            If Not rs_20.EOF Then
                mRsAux = "select id_no from inf " & "where bt = '" & rs_20!bt & "' " & "  and tran_type = '" & _
                    rs_20!our_tran_type & "' " & "  and vchno = '" & rs_20!our_vchno & "' "
                Call OpenRecordset(rs_1c, "select id_no from inf " & "where bt = '" & rs_20!bt & "' " & _
                    "  and tran_type = '" & rs_20!our_tran_type & "' " & "  and vchno = '" & rs_20!our_vchno & _
                    "' ")
                If Not (rs_1c.RecordCount) Then
                    mRsAux = "select id_no from inf " & "where bt = 'JV' " & "  and tran_type = '" & _
                        rs_20!our_tran_type & "' " & "  and vchno = '" & rs_20!our_vchno & "' "
                    Call OpenRecordset(rs_1c, "select id_no from inf " & "where bt = 'JV' " & _
                        "  and tran_type = '" & rs_20!our_tran_type & "' " & "  and vchno = '" & _
                        rs_20!our_vchno & "' ")
                    If Not (rs_1c.RecordCount) Then
                        MsgBox rs_1c.RecordCount, 0
                        rs_20!bt = "JV"
                        rs_20.Update
                    End If
                End If
                rs_20.MoveNext
            End If
        Loop
    End If
End Sub

Private Sub SaveRecord_11e2c70()
    Dim rs_14 As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim rs_30 As ADODB.Recordset
    gCon.BeginTrans
    mRsAux = "select * from uid"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from uid", gCon, adOpenDynamic, adLockOptimistic
    mRsAux = "select * from opbank"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from opbank", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from opbill"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from opbill", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_30.EOF Then
            Me = "update billhist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_30!bt & _
                "' " & "  and tran_type = '" & rs_30!tran_type & "' " & "  and vchno = '" & rs_30!VchNo & _
                "'"
            gCon.Execute "update billhist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & _
                rs_30!bt & "' " & "  and tran_type = '" & rs_30!tran_type & "' " & "  and vchno = '" & _
                rs_30!VchNo & "'"
            mRsAux = "update payhist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt2 = '" & rs_30!bt & _
                "' " & "  and tran_type = '" & rs_30!tran_type & "' " & "  and vchno = '" & rs_30!VchNo & _
                "'"
            gCon.Execute "update billhist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & _
                rs_30!bt & "' " & "  and tran_type = '" & rs_30!tran_type & "' " & "  and vchno = '" & _
                rs_30!VchNo & "'"
            rs_30!uid = rs_24!uid
            rs_30.Update
            rs_30.MoveNext
        End If
    Loop
    mRsAux = "select * from opPayHist"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "update billhist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_30!bt & "' " & _
        "  and tran_type = '" & rs_30!tran_type & "' " & "  and vchno = '" & rs_30!VchNo & _
        "'", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_28.EOF Then
                Me = "update payhist " & "set our_uid = " & CStr(rs_24!uid) & " " & "where bt = '" & _
                    rs_28!bt & "' " & "  and our_tran_type = '" & rs_28!tran_type & "' " & _
                    "  and our_vchno = '" & rs_28!VchNo & "'"
                gCon.Execute "update payhist " & "set our_uid = " & CStr(rs_24!uid) & " " & "where bt = '" & _
                    rs_28!bt & "' " & "  and our_tran_type = '" & rs_28!tran_type & "' " & _
                    "  and our_vchno = '" & rs_28!VchNo & "'"
                rs_28!uid = rs_24!uid
                rs_28.Update
            End If
        Loop
    Loop
    mRsAux = "select * from sauda order by saudadocno"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "update payhist " & "set our_uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_28!bt & _
        "' " & "  and our_tran_type = '" & rs_28!tran_type & "' " & "  and our_vchno = '" & rs_28!VchNo & _
        "'", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from inf " & "where left(id_no,1) <> '9' " & "order by format(vchdate,'yyyymmdd'),vchno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from inf " & "where left(id_no,1) <> '9' " & _
        "order by format(vchdate,'yyyymmdd'),vchno", gCon, adOpenDynamic, adLockOptimistic
    Do
        Me = "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update EffLine " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update ExcPla " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type2 = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update InfRem " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and doc_no = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update PTH " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update PTL " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update PTHL " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update PTHL1 " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update PTLL " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update BillHist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & _
            "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update PayHist " & "set uid = " & CStr(rs_24!uid) & " " & "where bt2 = '" & rs_20!bt & _
            "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update PayHist " & "set our_uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & _
            "' " & "  and our_tran_type = '" & rs_20!tran_type & "' " & "  and our_vchno = '" & rs_20!VchNo & _
            "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update INF " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & rs_20!VchNo & "' " & "  and id_no = '9" & _
            Mid(rs_20!id_no, 2, 9) & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update EFF " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & rs_20!VchNo & "' " & "  and id_no = '9" & _
            Mid(rs_20!id_no, 2, 9) & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update TakaDet " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update Receiptmst " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & _
            "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and receiptdocno = '" & rs_20!VchNo & _
            "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update Receiptdet " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & _
            "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and receiptdocno = '" & rs_20!VchNo & _
            "'"
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update Salmst " & "set uid = " & CStr(rs_24!uid) & " " & "where saldocno = " & _
            CStr(Val(rs_20!VchNo)) & " "
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        mRsAux = "update Saldet " & "set uid = " & CStr(rs_24!uid) & " " & "where saldocno = " & _
            CStr(Val(rs_20!VchNo)) & " "
        gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
            "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & "'"
        rs_20!uid = rs_24!uid
        rs_20.Update
        rs_20.MoveNext
    Loop
    mRsAux = "select * from Issuemst " & "order by issuedocno"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
        "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & _
        "'", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_14.EOF Then
            mRsAux = "update issuedet " & "set uid = " & CStr(rs_24!uid) & " " & "where issuedocno = " & _
                rs_14!issuedocno
            gCon.Execute "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & _
                "' " & "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & _
                "'"
            rs_14!uid = rs_24!uid
            rs_14.Update
            rs_14.MoveNext
        End If
    Loop
    mRsAux = "select * from lrh " & "order by format(lr_date,'yyyymmdd'),lr_no"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "update Eff " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = '" & rs_20!bt & "' " & _
        "  and tran_type = '" & rs_20!tran_type & "' " & "  and vchno = '" & rs_20!VchNo & _
        "'", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from DesignMst order by designdocno"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from DesignMst order by designdocno", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                mRsAux = "update DesignDet " & "set uid = " & CStr(rs_24!uid) & " " & "where designdocno = " & _
                    rs_14!designdocno & " "
                gCon.Execute "update DesignDet " & "set uid = " & CStr(rs_24!uid) & " " & _
                    "where designdocno = " & rs_14!designdocno & " "
                mRsAux = "update Designtaka " & "set uid = " & CStr(rs_24!uid) & " " & _
                    "where designdocno = " & rs_14!designdocno & " "
                gCon.Execute "update Designtaka " & "set uid = " & CStr(rs_24!uid) & " " & _
                    "where designdocno = " & rs_14!designdocno & " "
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from RecMst order by recdocno"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from RecMst order by recdocno", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                mRsAux = "update RecDet " & "set uid = " & CStr(rs_24!uid) & " " & "where recdocno = " & _
                    rs_14!recdocno & " "
                gCon.Execute "update RecDet " & "set uid = " & CStr(rs_24!uid) & " " & "where recdocno = " & _
                    rs_14!recdocno & " "
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from CUTH order by doc_no"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from CUTH order by doc_no", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                mRsAux = "update cutl " & "set uid = " & CStr(rs_24!uid) & " " & "where doc_no = " & _
                    rs_14!doc_no & " "
                gCon.Execute "update cutl " & "set uid = " & CStr(rs_24!uid) & " " & "where doc_no = " & _
                    rs_14!doc_no & " "
                mRsAux = "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CM' " & _
                    "  and tran_type = '99' " & "  and doc_no = '" & rs_14!doc_no & "'"
                gCon.Execute "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CM' " & _
                    "  and tran_type = '99' " & "  and doc_no = '" & rs_14!doc_no & "'"
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from JobIssue order by BillNo"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from JobIssue order by BillNo", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                mRsAux = "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'JI' " & _
                    "  and doc_no = '" & rs_14!billno & "'"
                gCon.Execute "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'JI' " & _
                    "  and doc_no = '" & rs_14!billno & "'"
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from JobReceipt order by receiptNo"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from JobReceipt order by receiptNo", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                mRsAux = "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'JR' " & _
                    "  and doc_no = '" & rs_14!receiptno & "'"
                gCon.Execute "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'JR' " & _
                    "  and doc_no = '" & rs_14!receiptno & "'"
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from production order by prod_doc_No"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from production order by prod_doc_No", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                mRsAux = "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'PR' " & _
                    "  and tran_type = '01' " & "  and doc_no = '" & rs_14!prod_doc_no & "'"
                gCon.Execute "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'PR' " & _
                    "  and tran_type = '01' " & "  and doc_no = '" & rs_14!prod_doc_no & "'"
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    mRsAux = "select * from chh order by chno"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from chh order by chno", gCon, adOpenDynamic, adLockOptimistic
    Do
        Do
            If Not rs_14.EOF Then
                mRsAux = "update chl " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CH' " & _
                    "  and tran_type = '00' " & "  and chno = '" & rs_14!chno & "'"
                gCon.Execute "update chl " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CH' " & _
                    "  and tran_type = '00' " & "  and chno = '" & rs_14!chno & "'"
                mRsAux = "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CH' " & _
                    "  and tran_type = '00' " & "  and doc_no = '" & rs_14!chno & "'"
                gCon.Execute "update ItemTrn " & "set uid = " & CStr(rs_24!uid) & " " & "where bt = 'CH' " & _
                    "  and tran_type = '00' " & "  and doc_no = '" & rs_14!chno & "'"
                rs_14!uid = rs_24!uid
                rs_14.Update
            End If
        Loop
    Loop
    rs_24!uid = rs_24!uid
    rs_24.Update
    gCon.CommitTrans
End Sub

Private Sub Proc_011ece90()
    Dim rs_18 As ADODB.Recordset
    Dim rs_1c As ADODB.Recordset
    Dim vVar_88 As Variant
    Dim vVar_c8 As Variant
    mRsAux = "select * from eff " & "where (bt+tran_type+vchno) not in (select (bt+tran_type+vchno) from inf)"
    mRsAux = "select * from eff "
    Set rs_1c = New ADODB.Recordset
    mRsAux = "select * from inf"
    Set rs_18 = New ADODB.Recordset
    Do
        mRsAux = "bt = '" & txt_uid.Value & "' and " & "tran_type = '" & vVar_88 & "' and " & "vchno = '" & _
            vVar_c8 & "' "
    Loop
End Sub

Private Sub Proc_011ef250()
    Dim rs_18 As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim vVar_124 As Variant
    Dim vVar_a4 As Variant
    Dim vVar_e4 As Variant
    Me = "select * from ptl " & "order by bt,tran_type,vchno,line_no"
    Set rs_28 = New ADODB.Recordset
    Me = "select * from ptll " & "order by bt,tran_type,vchno,line_no,line"
    Set rs_24 = New ADODB.Recordset
    Me = "select * from pthl " & "order by bt,tran_type,vchno,line"
    Set rs_18 = New ADODB.Recordset
    Me = "select distinct bt,tran_type,vchno  from pthl "
    Set rs_20 = New ADODB.Recordset
    Do
        mRsAux = "bt = '" & txt_uid.Value & "' and " & "tran_type = '" & vVar_a4 & "' and " & "vchno = '" & _
            vVar_e4 & "' and " & "line_no = " & vVar_124
    Loop
    mRsAux = "select * from pthl " & "order by bt,tran_type,vchno,line"
    mRsAux = "select distinct bt,tran_type,vchno  from pthl "
    mRsAux = "select * from pth " & "order by bt,tran_type,vchno"
    Do
        mRsAux = "bt = '" & txt_uid.Value & "' and " & "tran_type = '" & vVar_a4 & "' and " & "vchno = '" & _
            vVar_e4 & "'"
    Loop
End Sub
