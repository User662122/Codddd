VERSION 5.00
Begin VB.Form frmOPT
   Caption         =   "frmOPT"
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin VB.ComboBox cbo_334
   End
End
Attribute VB_Name = "frmOPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmOPT (Forms/Masters/frmOPT.frm)
' SQL/ADO Procs : 7 (Total Procedures in Binary: 13)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b8 As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_d66370()
    Dim rs_34 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_140 As Variant
    Dim vVar_150 As Variant
    Dim vVar_180 As Variant
    Dim vVar_190 As Variant
    Dim vVar_210 As Variant
    Dim vVar_344 As Variant
    Dim vVar_70 As Variant
    Dim vVar_90 As Variant
    mField_c8 = gCompName
    mField_b0 = "select * from sysinfo order by code"
    Set rs_34 = New ADODB.Recordset
    mField_b0 = "select * from company " & "where companyno = " & CStr("select * from company " & _
        "where companyno = ")
    Set rs_34 = New ADODB.Recordset
    mField_c8 = vVar_70
    mField_b0 = "select * from COMPLOC " & "where companyno = " & vVar_70 & " order by LAST_ACCESS DESC"
    Set rs_34 = New ADODB.Recordset
    If 1 = 0 Then
        MsgBox "New Year Not Found", 64, "Message"
    End If
    Me = rs_34 & "\dbf\ACCURATEYEAREND.MDB"
    mField_b8 = rs_34 & "\dbf\" & vVar_70
    mField_c0 = rs_34 & "\dbf\" & vVar_70 & "'" & rs_34
    MsgBox "Can't Transfer OP.Balance", vVar_90, "Can't Transfer OP.Balance"
    Me = "select * from issuemst " & "where ReceiptFin <> 'Y' "
    Set rs_34 = New ADODB.Recordset
    Me = "select * from issuemst "
    Set rs_34 = New ADODB.Recordset
    Me = "select * from accmst order by acc_code"
    Set rs_34 = New ADODB.Recordset
    Me = "select * from accmst order by acc_code"
    Set rs_34 = New ADODB.Recordset
    If rs_34 < 0 Then
        Do
            Do
                Do
                    If mField_cc <= vVar_344 Then
                        mField_cc = 1
                    End If
                Loop
            Loop
        Loop
        mField_b0 = "delete from billhist " & "where bt = 'PU' " & "  and left(VchNo,2) = 'O-' "
        mField_b0 = "delete from opbill " & "where bt = 'PU' " & "  and left(VchNo,2) = 'O-' "
        mField_b0 = "select * from billhist " & "where adj_amt < tran_amt " & "  and BT = 'PU'"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from opbill"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "delete from oppayhist " & "where (bt = 'PA' or bt = 'DN') " & "  and left(VchNo,2) = 'O-' "
        mField_b0 = "select * from inf " & "where tran_amt > adj_amt " & "  and (bt = 'PA' or bt = 'DN') "
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from oppayhist"
        Set rs_34 = New ADODB.Recordset
        Do
            mField_b0 = "'"
            Set rs_34 = New ADODB.Recordset
            Do
                Do
                    mField_b0 = "'"
                    Set rs_34 = New ADODB.Recordset
                Loop
            Loop
        Loop
        mField_b0 = "delete from oppayhist " & "where bt = 'RE' " & "  and left(VchNo,2) = 'O-' "
        mField_b0 = "select * from inf where tran_amt > adj_amt and bt = 'RE'"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from oppayhist"
        Set rs_34 = New ADODB.Recordset
        Do
            Do
                mField_b0 = "'"
                Set rs_34 = New ADODB.Recordset
                Do
                    Do
                        mField_b0 = "'"
                        Set rs_34 = New ADODB.Recordset
                    Loop
                Loop
            Loop
        Loop
        mField_b0 = "select * from oppayhist where total_amt > adj_amt and bt = 'RE'"
        Set rs_34 = New ADODB.Recordset
        MsgBox "JV Process Under Development...Pl. Try After Some Days", 0
        Me = "delete from billhist " & "where bt = 'JV' " & "  and left(VchNo,2) = 'O-' "
        Me = "delete from opbill " & "where bt = 'JV' " & "  and left(VchNo,2) = 'O-' "
        Me = "delete from oppayhist " & "where bt = 'JV' " & "  and left(VchNo,2) = 'O-' "
        Me = "select * from billhist " & "where adj_amt < tran_amt " & "  and BT = 'JV'"
        Set rs_34 = New ADODB.Recordset
        Me = "select * from opbill"
        Set rs_34 = New ADODB.Recordset
        Me = "select * from payhist " & "where total_amt > adj_amt " & "  and bt = 'JV'"
        Set rs_34 = New ADODB.Recordset
        Me = "select * from oppayhist"
        Set rs_34 = New ADODB.Recordset
        Me = "select * from inf where bt = 'JV'"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from PAYHIST " & "where bt = 'JV'"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from BILLHIST " & "where bt = 'JV'"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select eff.*,accm.Acc_Type from EFF as eff,accmst as accm " & _
            "where eff.bt = 'JV' and eff.acc_code = accm.acc_code"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from INF " & "where bt = 'JV'"
        Set rs_34 = New ADODB.Recordset
        Me = "select * from billhist " & "where adj_amt > 0 and tran_amt - adj_amt > 0 " & _
            "  and bt <> 'PU' " & "order by acc_code"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "' "
        Set rs_34 = New ADODB.Recordset
        mField_b0 = vVar_180
        Set rs_34 = New ADODB.Recordset
        mField_b0 = vVar_210
        Set rs_34 = New ADODB.Recordset
        mField_b0 = vVar_140
        Set rs_34 = New ADODB.Recordset
        Me = "select * from billhist " & "where adj_amt > 0 and tran_amt - adj_amt > 0 " & _
            "  and bt <> 'SL' " & "order by acc_code"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "' "
        Set rs_34 = New ADODB.Recordset
        mField_b0 = Right(0, 8)
        Set rs_34 = New ADODB.Recordset
        mField_b0 = vVar_210
        Set rs_34 = New ADODB.Recordset
        mField_b0 = vVar_140
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "update inf set adj_amt = 0"
        mField_b0 = "update billhist set adj_amt = 0"
        mField_b0 = "update oppayhist set adj_amt = 0"
        mField_b0 = "select * from payhist"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = vVar_190
        mField_b0 = vVar_150
        mField_b0 = 0
        mField_b0 = "select * from effline " & "where bankdate is null"
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "' "
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from opbank "
        Set rs_34 = New ADODB.Recordset
        mField_b0 = "select * from addr"
        Set rs_34 = New ADODB.Recordset
        If mField_cc <= vVar_344 Then
            mField_cc = 1
        End If
        MsgBox "Data Transfer Complited For New A/c Year", 64, "Sucessfully Done"
        MsgBox "Pl. Run Updation", 64, "Updation Require"
    End If
    sSqlQuery = "select * from eff "
    sSqlQuery = "select sum(adj_amt) from payhist "
    sSqlQuery = "select sum(adj_amt) from "
    sSqlQuery = "payhist where bt = '"
    sSqlQuery = "where bt2 = '"
    sSqlQuery = "update  oppayhist set adj_amt = adj_amt + "
    sSqlQuery = "update  inf set adj_amt = adj_amt + "
    sSqlQuery = "update  billhist set adj_amt = adj_amt + "
    sSqlQuery = "select acc_code2,tran_amt,dbcr from eff "
End Sub

Private Sub QueryData_d83ea0()
    Dim cn_20 As ADODB.Connection
    Set cn_20 = New ADODB.Connection
    cn_20.CommandTimeout = 100
    cn_20.CursorLocation = adUseClient
    mField_c4 = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & mField_c0 & _
        "\Accurate.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=" & gDbPassword
    cn_20.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & mField_c0 & _
        "\Accurate.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=" & gDbPassword
End Sub

Private Sub Proc_00d84050()
    Dim rs_1c As ADODB.Recordset
    mField_b0 = "select * from accmst order by acc_code"
    Set rs_1c = New ADODB.Recordset
    mField_b0 = "select * from accmst order by acc_code"
    Set rs_1c = New ADODB.Recordset
    mField_b0 = "select * from accbom order by compon_code"
    Set rs_1c = New ADODB.Recordset
    mField_b0 = "select * from accbom order by compon_code"
    Set rs_1c = New ADODB.Recordset
    mField_b0 = "select * from item"
    Set rs_1c = New ADODB.Recordset
    MsgBox "Data Transfer Complited For New A/c Year", 64, "Sucessfully Done"
End Sub

Private Sub Proc_00d870e0()
    Dim rs_24 As ADODB.Recordset
    MsgBox "Do You Want To Intialise With ZERO For Op. Bal In New Year ?", 36, "Initialise ZERO In all Account"
    If MsgBox "Do You Want To Intialise With ZERO For Op. Bal In New Year ?", 36, "Initialise ZERO In all Account" <> 6 Then
        mField_b0 = "update accmst " & "set op_bal = 0"
    Else
    End If
    mField_b0 = "select * from accmst order by lvl,acc_code"
    Set rs_24 = New ADODB.Recordset
    mField_b0 = "select * from accmst order by acc_code"
    Set rs_24 = New ADODB.Recordset
    mField_b0 = "select * from control " & "where prog_name = 'ACCMST'"
    Set rs_24 = New ADODB.Recordset
    Do
        Do
            mField_b0 = "select * from accbom " & "where compon_code = '" & "' "
            Set rs_24 = New ADODB.Recordset
            mField_b0 = "select * from accmst " & "where acc_code = '" & "'"
            Set rs_24 = New ADODB.Recordset
            mField_b0 = "select * from accmst " & "where name = '" & "'"
            Set rs_24 = New ADODB.Recordset
            mField_b0 = "select * from accbom order by compon_code"
            Set rs_24 = New ADODB.Recordset
        Loop
    Loop
    mField_b0 = "select * from accbom order by compon_code"
    Set rs_24 = New ADODB.Recordset
    mField_b0 = "select * from accbom order by compon_code"
    Set rs_24 = New ADODB.Recordset
    mField_b0 = "select * from item"
    Set rs_24 = New ADODB.Recordset
End Sub

Private Sub DeleteRecord_d8b9a0()
    Dim rs_68 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_10c As Variant
    Dim vVar_12c As Variant
    Dim vVar_18c As Variant
    Dim vVar_1dc As Variant
    Dim vVar_48 As Variant
    Dim vVar_4c As Variant
    Dim vVar_9c As Variant
    Dim vVar_ec As Variant
    mField_b0 = "select * from accmst order by acc_code"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "DELETE FROM tmpout"
    mField_b0 = "select * from ldr1"
    Call OpenRecordset(mField_9c, "select * from ldr1")
    mField_b0 = "select a.*,b.name,b.acc_code " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & _
        "  and (b.acc_type = '02' or b.acc_type = '52') " & "where a.compon_code = b.acc_code " & _
        "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '01' or b.acc_type = '51') " & _
        "  and b.sys_flag <> 'Y' " & "order by b.name,parent_code,compon_code"
    Call OpenRecordset(mField_44, "select a.*,b.name,b.acc_code " & "from accbom a,accmst b " & _
        "where a.compon_code = b.acc_code " & "  and b.grp_flag <> 'Y' " & _
        "  and (b.acc_type = '02' or b.acc_type = '52') " & "where a.compon_code = b.acc_code " & _
        "  and b.grp_flag <> 'Y' " & "  and (b.acc_type = '01' or b.acc_type = '51') " & _
        "  and b.sys_flag <> 'Y' " & "order by b.name,parent_code,compon_code")
    If gDefaultTranType = "Payment" Then
        mField_b0 = "select a.*,b.name " & "from billhist a, accmst b, ldr1 c, trantype d " & _
            "where a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & "  and a.bt = d.bt " & _
            "  and a.tran_type = d.tran_type " & "  and (d.bt = 'PU' or d.bt = 'CN' or d.bt = 'JV') " & _
            "  and adj_amt < tran_amt " & "order by a.vchdate,a.vchno,a.bt,a.tran_type"
    Else
        mField_b0 = vVar_4c & vVar_48 & "where a.acc_code = b.acc_code " & "  and a.acc_code = c.acc_code " & _
            "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & _
            "  and (d.bt = 'SL' or d.bt = 'DN' or d.bt = 'JV') " & "  and adj_amt < tran_amt " & _
            "order by a.vchdate,a.vchno,a.bt,a.tran_type"
    End If
    Call OpenRecordset(mField_80, vVar_4c & vVar_48 & "where a.acc_code = b.acc_code " & _
        "  and a.acc_code = c.acc_code " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & _
        "  and (d.bt = 'SL' or d.bt = 'DN' or d.bt = 'JV') " & "  and adj_amt < tran_amt " & _
        "order by a.vchdate,a.vchno,a.bt,a.tran_type")
    mField_b0 = "select * from tmpout " & "order by acc_code,vchdate,vchno"
    Call OpenRecordset(mField_a0, "select * from tmpout " & "order by acc_code,vchdate,vchno")
    Do
        mField_b0 = "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & "where vchno = '" & "' " & _
            "  and bt2 = '" & vVar_ec & "' " & "  and tran_type = '" & vVar_12c & "' "
        Call OpenRecordset(0, "select sum(adj_amt + disc_amt) as AMT  " & "from payhist " & _
            "where vchno = '" & "' " & "  and bt2 = '" & vVar_ec & "' " & "  and tran_type = '" & vVar_12c & _
            "' ")
        mField_b0 = "select * " & "from payhist " & "where vchno = '" & "' " & "  and bt2 = '" & vVar_ec & _
            "' " & "  and tran_type = '" & vVar_12c & "' " & "order by our_vchno"
        Call OpenRecordset(mField_94, "select * " & "from payhist " & "where vchno = '" & "' " & _
            "  and bt2 = '" & vVar_ec & "' " & "  and tran_type = '" & vVar_12c & "' " & _
            "order by our_vchno")
    Loop
    Do
        mField_b0 = vVar_9c & "' " & "  and total_amt - adj_amt > 0 "
        Call OpenRecordset(mField_74, vVar_9c & "' " & "  and total_amt - adj_amt > 0 ")
        mField_b0 = vVar_9c & "' "
        Call OpenRecordset(mField_6c, vVar_9c & "' ")
        Do
            mField_b0 = vVar_18c
            Call OpenRecordset(mField_94, vVar_18c)
            mField_b0 = ""
            Call OpenRecordset(mField_a8, "")
        Loop
    Loop
    Do
        Do
            mField_b0 = "delete from billhist " & "where acc_code = '" & "' " & "  and left(VchNo,2) = 'O-' "
            mField_b0 = "delete from opbill " & "where acc_code = '" & "' " & "  and left(VchNo,2) = 'O-' "
            mField_b0 = "delete from oppayhist " & "where acc_code = '" & "' " & "  and left(VchNo,2) = 'O-' "
            MsgBox "Data Not Found In NEW : " & " " & (-1 * ((-1 * 0) - 0)) & "Please Contect Your Vendor", 0
        Loop
    Loop
    mField_b0 = "select bt,tran_type,trim(mid(vchno,3,8)) as vchno,count(*) " & "from tmpout " & _
        "where (grp_flag = 1 or grp_flag = 4) " & "group by bt,tran_type,trim(mid(vchno,3,8)) " & _
        "having count(*) > 1 "
    Set rs_68 = New ADODB.Recordset
    Do
        Do
            mField_b0 = "select *  " & "from tmpout " & "where bt = '" & "' and tran_type = '" & _
                "Data Not Found In NEW : " & (-1 * ((-1 * 0) - 0)) & "' and trim(mid(vchno,3,8)) = '" & _
                Trim(0) & "' "
            Set rs_68 = New ADODB.Recordset
        Loop
    Loop
    mField_b0 = "select * from billhist " & "where left(VchNo,2) = 'O-'"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from opbill " & "where left(VchNo,2) = 'O-'"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from tmpout " & "where grp_flag = 1"
    Set rs_68 = New ADODB.Recordset
    MsgBox "Data Not Found In NEW : " & " " & Right(0, 8) & " Please Contect Your Vendor", 0
    mField_b0 = "select * from oppayhist " & "where left(VchNo,2) = 'O-'"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from payhist " & "where left(VchNo,2) = 'O-'"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from tmpout " & "where (grp_flag = 2) "
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from oppayhist " & "where BT = '" & "' " & "  and id_no = 'O-" & Right(0, 8) & "'"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from payhist " & "where BT = '" & "' " & "  and id_no = 'O-" & Right(0, 8) & "' " & _
        "  and BT2 = '" & "select *  " & "from tmpout " & "where bt = '" & "' and tran_type = '" & _
        "Data Not Found In NEW : " & (-1 * ((-1 * 0) - 0)) & "' and trim(mid(vchno,3,8)) = '" & Trim(0) & _
        "' " & "' " & "  and vchno = '" & Right(0, 8) & "' " & "  and tran_type = '" & vVar_1dc & "'"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from tmpout " & "where bt = '" & "' " & "  and vchno = '" & "' " & _
        "  and tran_type = '" & "select * from payhist " & "where BT = '" & "' " & "  and id_no = 'O-" & _
        Right(0, 8) & "' " & "  and BT2 = '" & "'"
    Set rs_68 = New ADODB.Recordset
    MsgBox "Data Not Found In NEW : " & " " & (Val("") + Right(0, 8)), vVar_10c, "Please Contect Your Vendor"
    mField_b0 = "select * from oppayhist " & "where left(VchNo,2) = 'O-'"
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from tmpout " & "where (grp_flag = 4) "
    Set rs_68 = New ADODB.Recordset
    mField_b0 = "select * from oppayhist " & "where BT = '" & "' " & "  and id_no = 'O-" & Right(0, 8) & "'"
    Set rs_68 = New ADODB.Recordset
    MsgBox "Data Not Found In NEW : " & " " & ("" + 0), vVar_10c, "Please Contect Your Vendor"
    sSqlQuery = "delete from ldr1"
    sSqlQuery = "select * from eff "
    sSqlQuery = "where (bt = 'PA' or bt = 'DN' or (bt = 'JV' and dbcr = 'D' and tran_type <> '00')) "
    sSqlQuery = "where (bt = 'RE' or bt = 'CN' or (bt = 'JV' and dbcr = 'C' and tran_type <> '00')) "
    sSqlQuery = "order by vchdate,vchno,bt,tran_type"
    sSqlQuery = "select sum(adj_amt) "
    sSqlQuery = "where our_vchno = '"
    sSqlQuery = "select * from effline "
End Sub

Private Sub AddRecord_da1a00()
    Dim rs_18 As ADODB.Recordset
    mField_b0 = "select * from priselist order by acc_code,itemcode,bt"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from priselist order by acc_code,itemcode,bt", gCon, adOpenDynamic, adLockOptimistic
    mField_b0 = "select * from priselist order by acc_code"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from priselist order by acc_code", mRs, adOpenDynamic, adLockOptimistic
    If rs_18.RecordCount > 0 Then
        rs_18.MoveFirst
        Do
            Do
                If Not mField_44.EOF Then
                    mField_b0 = "select * from priselist " & "where acc_code = '" & rs_18!acc_code & "' " & _
                        "  and bt = '" & rs_18!bt & "' " & "  and itemcode = " & rs_18!itemcode & " "
                    Set rs_18 = New ADODB.Recordset
                    rs_18.Open rs_18, mRs, adOpenDynamic, adLockOptimistic
                    If rs_18.RecordCount <= 0 Then
                        rs_18.AddNew
                        rs_18!bt = mField_44!bt
                        rs_18!acc_code = mField_44!acc_code
                        rs_18!itemcode = mField_44!itemcode
                        rs_18!Rate = mField_44!Rate
                        rs_18!UNIT = mField_44!UNIT
                        rs_18!lstdate = mField_44!lstdate
                        If rs_18 < 0 Then
                            If Format(mField_44!lstdate, "yyyymmdd") < Format(rs_18!lstdate, "yyyymmdd") Then
                                rs_18!Rate = mField_44!Rate
                                rs_18!UNIT = mField_44!UNIT
                                rs_18!lstdate = mField_44!lstdate
                                rs_18.Update
                            End If
                        End If
                    End If
                End If
            Loop
        Loop
    End If
End Sub

Private Sub SaveRecord_da30a0()
    Dim rs_18 As ADODB.Recordset
    mField_b0 = "select * from accmst order by lvl,acc_code"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from accmst order by lvl,acc_code", gCon, adOpenDynamic, adLockOptimistic
    mField_b0 = "select * from accmst order by acc_code"
    Set rs_18 = New ADODB.Recordset
    If rs_18 < 0 Then
        Do
            rs_18.Find "name = '" & rs_18!Name & "'"
            If Not rs_18.EOF Then
                mField_b0 = "select * from accbom " & "where compon_code = '" & rs_18!acc_code & "'"
                Set rs_18 = New ADODB.Recordset
                rs_18.Open "select * from accbom " & "where compon_code = '" & rs_18!acc_code & _
                    "'", gCon, adOpenDynamic, adLockOptimistic
                mField_b0 = "select * from accbom " & "where compon_code = '" & rs_18!acc_code & "'"
                Set rs_18 = New ADODB.Recordset
                rs_18.Open "select * from accbom " & "where compon_code = '" & rs_18!acc_code & _
                    "'", mRs, adOpenDynamic, adLockOptimistic
                If Not rs_18.EOF Then
                    rs_18!parent_code = rs_18!parent_code
                    rs_18.Update
                End If
            End If
            rs_18.MoveNext
        Loop
    End If
End Sub
