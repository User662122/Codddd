VERSION 5.00
Begin VB.Form frmVat201
   Caption         =   "frmVat201"
End
Attribute VB_Name = "frmVat201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmVat201 (Forms/Reports_Registers_Stock_Tax/frmVat201.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_108 As Variant
Private mField_10a As Variant
Private mField_10c As Variant
Private mField_110 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mField_ec As Variant
Private mField_f0 As Variant
Private mField_f4 As Variant
Private mField_f8 As Variant
Private mField_fc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub AddRecord_12bee90()
    Dim sVar_24 As String
    Dim sVar_28 As String
    Dim sVar_2c As String
    Dim sVar_34 As String
    Dim sVar_40 As String
    Dim vVar_24 As Variant
    mField_10c = Format(ctl_314.Text, "yyyymm")
    mSql = "select * from Vatmonth " & "where yyyymm = '" & Format(ctl_314.Text, "yyyymm") & "'"
    Call OpenRecordset(mRs, "select * from Vatmonth " & "where yyyymm = '" & Format(ctl_314.Text, "yyyymm") & "'")
    If mRs.RecordCount <= 0 Then
        mSql = "select * from Vatmonth " & "where yyyymm = '200604'"
        Call OpenRecordset(mRsTemp, "select * from Vatmonth " & "where yyyymm = '200604'")
        If mRsTemp.RecordCount <= 0 Then
            MsgBox "VAT Master data Not FOUND", 64, "Message"
        End If
        Do
            If Not mRsTemp.EOF Then
                mRs.AddNew
                mRs!SRNO = mRsTemp!SRNO
                mRs!yyyymm = mField_10c
                mRs!Name = mRsTemp!Name
                mRs!uflag = mRsTemp!uflag
                mRs.Update
                mRsTemp.MoveNext
            End If
        Loop
    End If
    mSql = "update vatmonth set field1 = 0,field2 = 0,field3 = 0 " & "where yyyymm = '" & mField_10c & "' " & _
        "  and uflag = 0"
    gCon.Execute "update vatmonth set field1 = 0,field2 = 0,field3 = 0 " & "where yyyymm = '" & mField_10c & _
        "' " & "  and uflag = 0"
    mSql = "select count(*) from vatmonth " & "where yyyymm < '" & mField_10c & "' "
    Call OpenRecordset(mRsTemp, "select count(*) from vatmonth " & "where yyyymm < '" & mField_10c & "' ")
    If 0 <= mRsTemp.Fields(0) Then
        mSql = "select sum(openexc) from item"
        Call OpenRecordset(mRsTemp, "select sum(openexc) from item")
    Else
        mSql = "select * from vatmonth " & _
            "where srno = 55 and yyyymm in (select max(yyyymm) from vatmonth " & _
            "                 where yyyymm < '" & mField_10c & " "
        Call OpenRecordset(mRsTemp, "select * from vatmonth " & _
            "where srno = 55 and yyyymm in (select max(yyyymm) from vatmonth " & _
            "                 where yyyymm < '" & mField_10c & " ")
    End If
    mSql = "select * from Vatmonth " & "where yyyymm = '" & mField_10c & "'"
    Call OpenRecordset(mRs, "select * from Vatmonth " & "where yyyymm = '" & mField_10c & "'")
    mRs.MoveFirst
    mRs.Find "srno = 37"
    mRs!field1 = Val(mRsTemp!field1)
    mRs.Update
    mRs.Requery
    sVar_24 = "F201"
    Call GetPrintSetup()
    mField_104 = vVar_24
    mSql = "select sum(a.netamt) from pth a,accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.acc_type = '02' " & "  and bt = 'CN' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'"
    Call OpenRecordset(mRsTemp, "select sum(a.netamt) from pth a,accmst b " & _
        "where a.acc_code = b.acc_code " & "  and b.acc_type = '02' " & "  and bt = 'CN' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "'")
    mSql = "select sum(a.netamt) from pth a,accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.acc_type = '02' " & "  and bt = 'DN' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "'"
    Call OpenRecordset(mRsTemp, "select sum(a.netamt) from pth a,accmst b " & _
        "where a.acc_code = b.acc_code " & "  and b.acc_type = '02' " & "  and bt = 'DN' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "'")
    mSql = "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & mField_10c & "' " & _
        "  and srno between 75 and 76"
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 75 and 76")
    mSql = "select sum(netamt) from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "'"
    Call OpenRecordset(mRsTemp, "select sum(netamt) from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "'")
    mSql = "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "'"
    Call OpenRecordset(mRsTemp, "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "'")
    sVar_24 = "#############.00"
    Call Proc_00705fd0()
    sVar_2c = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(netamt) from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'TF'"
    Call OpenRecordset(mRsTemp, "select sum(netamt) from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'TF'")
    sVar_28 = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'TF'"
    Call OpenRecordset(mRsTemp, "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'TF'")
    sVar_28 = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(netamt) from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (taxcode = 'OGS' or taxcode = 'BT')"
    Call OpenRecordset(mRsTemp, "select sum(netamt) from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (taxcode = 'OGS' or taxcode = 'BT')")
    sVar_28 = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (taxcode = 'OGS' or taxcode = 'BT')"
    Call OpenRecordset(mRsTemp, "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (taxcode = 'OGS' or taxcode = 'BT')")
    sVar_28 = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (tax_inv_no is null or trim(tax_inv_no) = '')"
    Call OpenRecordset(mRsTemp, "select sum(netamt) from pth " & "where bt = 'PU' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (tax_inv_no is null or trim(tax_inv_no) = '')")
    sVar_28 = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & mField_10c & "' " & _
        "  and srno between 3 and 9"
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 3 and 9")
    sVar_28 = "#############.00"
    Call Proc_00705fd0()
    sVar_34 = "#############.00"
    Call Proc_00705fd0()
    sVar_24 = "#############.00"
    Call Proc_00705fd0()
    sVar_2c = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & mField_10c & "' " & _
        "  and srno = 12 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2) from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno = 12 ")
    sVar_28 = "#############.00"
    Call Proc_00705fd0()
    sVar_34 = "#############.00"
    Call Proc_00705fd0()
    sVar_24 = "#############.00"
    Call Proc_00705fd0()
    sVar_2c = "#############.00"
    Call Proc_00705fd0()
    mSql = "select sum(netamt) from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "'"
    mSql = "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & "where a.bt = b.bt " & _
        "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 1"
    Call OpenRecordset(mRsTemp, "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & _
        "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & _
        "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 1")
    mSql = "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & "where a.bt = b.bt " & _
        "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 1"
    Call OpenRecordset(mRsTemp, "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & _
        "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & _
        "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 1")
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & "where a.bt = b.bt " & _
        "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 4"
    Call OpenRecordset(mRsTemp, "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & _
        "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & _
        "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and a.addons = " & "yyyymmdd" & " " & "  and a.per = 4")
    mSql = "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & "where a.bt = b.bt " & _
        "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & _
        " " & "  and a.per = 4"
    Call OpenRecordset(mRsTemp, "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & _
        "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & _
        "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & " " & "  and a.per = 4")
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & "where a.bt = b.bt " & _
        "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & _
        " " & "  and a.per = 12.5"
    Call OpenRecordset(mRsTemp, "select sum(b.netamt),sum(a.amount) " & "from pthl a,pth b " & _
        "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & _
        "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & " " & "  and a.per = 12.5")
    mSql = "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & "where a.bt = b.bt " & _
        "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & "  and b.bt = 'SL' " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & _
        " " & "  and a.per = 12.5"
    Call OpenRecordset(mRsTemp, "select sum(b.netamt),sum(a.amount) " & "from ptll a,pth b " & _
        "where a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.tran_type = b.tran_type " & _
        "  and b.bt = 'SL' " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and a.addons = " & Format(ctl_310.Text, "yyyymmdd") & " " & "  and a.per = 12.5")
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select bt,tran_type,vchno,netamt " & "from pth  " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' "
    Call OpenRecordset(mRsTemp, "select bt,tran_type,vchno,netamt " & "from pth  " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' ")
    Do
        If Not mRsTemp.EOF Then
            mSql = "select * from pthl " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & _
                mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and pthl.addons = " & _
                " " & "  and (per = 1 or per = 4 or per = 12.5)"
            Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsTemp!bt & "' " & _
                "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & _
                "  and pthl.addons = " & " " & "  and (per = 1 or per = 4 or per = 12.5)")
            If Not (mField_44.RecordCount) Then
                mSql = "select * from ptll " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & _
                    mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and addons = " & _
                    " " & "  and (per = 1 or per = 4 or per = 12.5)"
                Call OpenRecordset(mField_44, "select * from ptll " & "where bt = '" & mRsTemp!bt & "' " & _
                    "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & _
                    "' " & "  and addons = " & " " & "  and (per = 1 or per = 4 or per = 12.5)")
                If Not (mField_44.RecordCount) Then
                Else
                    Do
                        If Not mField_44.EOF Then
                            mField_44.MoveNext
                        End If
                    Loop
                End If
            End If
        End If
        mRsTemp.MoveNext
    Loop
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 15 and 18 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 15 and 18 ")
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    sVar_40 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select * from pth " & "where bt = 'SL' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and taxcode = 'OGS' "
    Call OpenRecordset(mRsTemp, "select * from pth " & "where bt = 'SL' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and taxcode = 'OGS' ")
    Do
        If Not mRsTemp.EOF Then
            mSql = "select sum(amount) from pthl " & "where bt = '" & mRsTemp!bt & "' " & _
                "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & _
                "  and addons = " & mRsTemp!VchNo & " " & "  and per = 4"
            Call OpenRecordset(mField_44, "select sum(amount) from pthl " & "where bt = '" & mRsTemp!bt & _
                "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & _
                "' " & "  and addons = " & mRsTemp!VchNo & " " & "  and per = 4")
            mSql = "select sum(amount) from ptll " & "where bt = '" & mRsTemp!bt & "' " & _
                "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & _
                "  and addons = " & mRsTemp!VchNo & " " & "  and per = 4"
            Call OpenRecordset(mField_44, "select sum(amount) from ptll " & "where bt = '" & mRsTemp!bt & _
                "' " & "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & _
                "' " & "  and addons = " & mRsTemp!VchNo & " " & "  and per = 4")
            mRsTemp.MoveNext
        End If
    Loop
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 19 and 21 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 19 and 21 ")
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    sVar_40 = "#########0.00"
    Call Proc_00705fd0()
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(a.netamt) " & "from pth a,addr b " & "where a.acc_code = b.acc_code " & _
        "  and a.bt = 'PU' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and b.tin_no is not null " & "  and trim(b.tin_no) <> ''"
    Call OpenRecordset(mRsTemp, "select sum(a.netamt) " & "from pth a,addr b " & _
        "where a.acc_code = b.acc_code " & "  and a.bt = 'PU' " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and b.tin_no is not null " & _
        "  and trim(b.tin_no) <> ''")
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(pth.netamt) " & "FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code " & _
        "where pth.acc_code = addr.acc_code " & "  and pth.bt = 'PU' " & _
        "  and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and (addr.tin_no is null " & _
        "       or trim(addr.tin_no) = '')"
    Call OpenRecordset(mRsTemp, "select sum(pth.netamt) " & _
        "FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code " & "where pth.acc_code = addr.acc_code " & _
        "  and pth.bt = 'PU' " & "  and format(pth.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' " & _
        "  and (addr.tin_no is null " & "       or trim(addr.tin_no) = '')")
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 24 and 26 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 24 and 26 ")
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(a.netamt),sum(c.amount) " & "from pth a,addr b, pthl c " & _
        "where a.acc_code = b.acc_code " & "  and a.bt = 'PU' " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and b.tin_no is not null " & _
        "  and trim(b.tin_no) <> '' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and c.addons = " & "yyyymmdd" & " " & "  and c.per = 1"
    Call OpenRecordset(mRsTemp, "select sum(a.netamt),sum(c.amount) " & "from pth a,addr b, pthl c " & _
        "where a.acc_code = b.acc_code " & "  and a.bt = 'PU' " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' " & "  and b.tin_no is not null " & _
        "  and trim(b.tin_no) <> '' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.vchno = c.vchno " & "  and c.addons = " & "yyyymmdd" & " " & "  and c.per = 1")
    mSql = "select pth.bt,pth.vchno,pth.tran_type,addr.tin_no,pth.netamt " & _
        "FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code " & "where pth.acc_code = addr.acc_code " & _
        "  and pth.bt = 'PU' " & "  and format(pth.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' "
    Call OpenRecordset(mField_44, "select pth.bt,pth.vchno,pth.tran_type,addr.tin_no,pth.netamt " & _
        "FROM PTH LEFT JOIN Addr ON PTH.Acc_Code = Addr.Acc_code " & "where pth.acc_code = addr.acc_code " & _
        "  and pth.bt = 'PU' " & "  and format(pth.vchdate,'yyyymmdd') between '" & _
        Format(ctl_314.Text, "yyyymmdd") & "' and '" & Format(ctl_310.Text, "yyyymmdd") & "' ")
    mSql = "select per,amount from pthl " & "where bt = '" & mField_44!bt & "' " & "  and vchno = '" & _
        mField_44!VchNo & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & "  and addons = " & _
        " " & "UNION " & "select per,amount from ptll " & "where bt = '" & mField_44!bt & "' " & _
        "  and vchno = '" & mField_44!VchNo & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & _
        "  and addons = " & mField_44!tran_type & " "
    Call OpenRecordset(mField_48, "select per,amount from pthl " & "where bt = '" & mField_44!bt & "' " & _
        "  and vchno = '" & mField_44!VchNo & "' " & "  and tran_type = '" & mField_44!tran_type & "' " & _
        "  and addons = " & " " & "UNION " & "select per,amount from ptll " & "where bt = '" & mField_44!bt & _
        "' " & "  and vchno = '" & mField_44!VchNo & "' " & "  and tran_type = '" & mField_44!tran_type & _
        "' " & "  and addons = " & mField_44!tran_type & " ")
    If Not mField_48.EOF Then
        mField_48.MoveNext
    End If
    mField_44.MoveNext
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select bt,tran_type,vchno,netamt " & " " & _
        "from PTH LEFT JOIN Addr ON (PTH.Acc_Code = Addr.Acc_code) " & "where pth.bt = 'PU' " & _
        "  and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' "
    Call OpenRecordset(mRsTemp, "select bt,tran_type,vchno,netamt " & " " & _
        "from PTH LEFT JOIN Addr ON (PTH.Acc_Code = Addr.Acc_code) " & "where pth.bt = 'PU' " & _
        "  and format(pth.vchdate,'yyyymmdd') between '" & Format(ctl_314.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' ")
    If Not mRsTemp.EOF Then
        mSql = "select * from pthl " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & _
            mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and pthl.addons = " & _
            " " & "  and (per = 1 or per = 4 or per = 12.5)"
        Call OpenRecordset(mField_44, "select * from pthl " & "where bt = '" & mRsTemp!bt & "' " & _
            "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & _
            "  and pthl.addons = " & " " & "  and (per = 1 or per = 4 or per = 12.5)")
        If Not (mField_44.RecordCount) Then
            mSql = "select * from ptll " & "where bt = '" & mRsTemp!bt & "' " & "  and tran_type = '" & _
                mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & "  and addons = " & _
                mRsTemp!VchNo & " " & "  and (per = 1 or per = 4 or per = 12.5)"
            Call OpenRecordset(mField_44, "select * from ptll " & "where bt = '" & mRsTemp!bt & "' " & _
                "  and tran_type = '" & mRsTemp!tran_type & "' " & "  and vchno = '" & mRsTemp!VchNo & "' " & _
                "  and addons = " & mRsTemp!VchNo & " " & "  and (per = 1 or per = 4 or per = 12.5)")
            If Not (mField_44.RecordCount) Then
            Else
                If Not mField_44.EOF Then
                    mField_44.MoveNext
                End If
            End If
        End If
        mRsTemp.MoveNext
    End If
    sVar_24 = "#########0.00"
    Call Proc_00705fd0()
    sVar_2c = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 29 and 32 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 29 and 32 ")
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 29 and 32 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 29 and 32 ")
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(37)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno = 35 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno = 35 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(38)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 37 and 38 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 37 and 38 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(39)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(40)
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(41)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(42)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(44)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 41 and 44 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 41 and 44 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(45)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(46)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = 19"
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(48)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(50)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = 46"
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(51)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(52)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(53)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(54)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(55)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(57)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(58)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(59)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 57 and 59 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 57 and 59 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(60)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(61)
    Call Proc_00711b20()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(62)
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(63)
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(67)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(68)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(69)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(70)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 67 and 70 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 67 and 70 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(71)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 67 and 70 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 67 and 70 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(72)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(75)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(76)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 75 and 76 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 75 and 76 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(77)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 75 and 76 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 75 and 76 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(78)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(81)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(82)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(83)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(84)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    mSql = "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & "where yyyymm = '" & _
        mField_10c & "' " & "  and srno between 81 and 84 "
    Call OpenRecordset(mRsTemp, "select sum(field1),sum(field2),sum(field3) " & "from vatmonth " & _
        "where yyyymm = '" & mField_10c & "' " & "  and srno between 81 and 84 ")
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(85)
    sVar_28 = "#########0.00"
    Call Proc_00705fd0()
    sVar_34 = "#########0.00"
    Call Proc_00705fd0()
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_12e5820()
    mSql = "select * from addons where name = 'GVAT'"
    Call OpenRecordset(mRsCheck, "select * from addons where name = 'GVAT'")
    If Not (mRsCheck.RecordCount) Then
        MsgBox "GVAT Not Define In Addons Master", 64, "Message"
    Else
        mField_108 = VBGlobal!addons
        Call OpenRecordset(VBGlobal, VBGlobal)
        If Not (VBGlobal.RecordCount) Then
            MsgBox "C.S.T   Not Define In Addons Master", 64, "Message"
        Else
            mField_10a = VBGlobal!addons
        End If
    End If
End Sub

Private Sub QueryData_12e5c90()
    Call Proc_00703b80()
    mSql = "select * from company"
    Call OpenRecordset(mRsAux, "select * from company")
End Sub

Private Sub SaveRecord_12e5ef0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    mRs.MoveFirst
    mRs.Find "srno = " & CStr(-104)
    mRs!field1 = pArg2
    mRs.Update
End Sub
