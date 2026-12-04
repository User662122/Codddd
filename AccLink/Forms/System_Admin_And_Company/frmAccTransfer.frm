VERSION 5.00
Begin VB.Form frmAccTransfer
   Caption         =   "frmAccTransfer"
   Begin VB.ComboBox cbo_prog_name
   End
   Begin VB.Label lbl_304
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_VchNo
   End
End
Attribute VB_Name = "frmAccTransfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAccTransfer (Forms/System_Admin_And_Company/frmAccTransfer.frm)
' SQL/ADO Procs : 12 (Total Procedures in Binary: 14)
' =============================================================================

Private mField_100 As Variant
Private mField_104 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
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
Private mSql As String

Private Sub Proc_01844c20()
    mSql.MoveFirst
    MsgBox "Please Select A/c Name From Selection List", 64, "Invalid A/c"
    mField_e4 = ctl_388!acc_code
End Sub

Private Sub Proc_018451e0()
    mField_90.MoveFirst
    MsgBox "Please Select A/c Name From Selection List", 64, "Invalid A/c"
    mField_f8 = ctl_370!acc_code
End Sub

Private Sub Proc_018457c0()
    mField_84.MoveFirst
    MsgBox "Invalid TAX CODE", 64, "Message"
End Sub

Private Sub Proc_01845ab0()
    mField_94.MoveFirst
    mField_94.Find "NAME = '" & ctl_36c.Value & "'"
    If mField_94.EOF Then
        MsgBox "Invalid TAX CODE", 64, "Message"
    End If
End Sub

Private Sub Proc_01845d60()
    mField_44.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
    If "" = "Invalid Transaction Type" Then
        MsgBox "A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup", 64, "Defination Not Done"
    Else
        cbo_VchNo.Text = Trim(Format(("A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup" + 1), "#########0"))
        cbo_VchNo.Text = Trim(cbo_VchNo)
        If Len(cbo_VchNo.Text) <> 9 Then
            cbo_VchNo.Text = cbo_VchNo & Trim(cbo_VchNo)
        End If
    End If
End Sub

Private Sub Proc_01846970()
    mField_88.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
    If "" = "Invalid Transaction Type" Then
        MsgBox "A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup", 64, "Defination Not Done"
    Else
        cbo_31c.Text = Trim(Format(("A/c Code Not Connect With Book Code Pl. Define It In Transaction Setup" + 1), "#########0"))
        cbo_31c.Text = Trim(cbo_31c)
        If Len(cbo_31c.Text) <> 9 Then
            cbo_31c.Text = cbo_31c & Trim(cbo_31c)
        End If
    End If
End Sub

Private Sub PrintReport_18475c0()
    Dim cn_30 As ADODB.Connection
    Dim rs_30 As ADODB.Recordset
    mField_f0 = 0x570744
    mField_ec = cbo_prog_name.Text
    mField_d8 = "PU"
    Set cn_30 = New ADODB.Connection
    cn_30.CommandTimeout = 0
    cn_30.CursorLocation = adUseClient
    mField_a0 = "SERVER=himora;DRIVER={Microsoft ODBC for Oracle};UID=" & cbo_prog_name.Text & ";PWD=" & 0x570744
    cn_30.Open "SERVER=himora;DRIVER={Microsoft ODBC for Oracle};UID=" & cbo_prog_name.Text & ";PWD=" & 0x570744
    mField_a0 = "Select * from trantype " & "where bt = '" & "PU" & "' " & "order by bt,name"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "Select * from trantype " & "where bt = '" & "PU" & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "Select * from trantype " & "where bt = 'DN' " & "order by bt,name"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "Select * from trantype " & "where bt = 'DN' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from taxcode order by taxcode"
    Call OpenRecordsetCon(mField_84, "select * from taxcode order by taxcode", gCon)
    ctl_384.ReportFileName = "Taxcode"
    Call OpenRecordsetCon(mField_94, "select * from taxcode order by taxcode", gCon)
    ctl_36c.ReportFileName = "Taxcode"
    mField_a0 = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_388.ReportFileName = "Acc_code"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_370.ReportFileName = "Acc_code"
    mField_a0 = "select * from control " & "where left(prog_name,5) = 'MRPTR'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from control " & _
        "where left(prog_name,5) = 'MRPTR'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from control "
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from control ", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from control "
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from control ", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from control where prog_name = 'ITEM'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from control where prog_name = 'ITEM'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from inf " & "where bt = '" & "PU" & "'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from inf " & "where bt = '" & "PU" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from eff " & "where bt = '" & "PU" & "'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from eff " & "where bt = '" & "PU" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from pth " & "where bt = '" & "PU" & "'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from pth " & "where bt = '" & "PU" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from ptl " & "where bt = '" & "PU" & "'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from ptl " & "where bt = '" & "PU" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from pthl " & "where bt = '" & "PU" & "'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from pthl " & "where bt = '" & "PU" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from addons"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from addons", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from accmst " & "order by acc_code"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from accmst " & "order by acc_code", gCon, adOpenDynamic, adLockOptimistic
    ctl_37c.ReportFileName = "acc_code"
    mField_a0 = "select * from addr " & "order by acc_code"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from addr " & "order by acc_code", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from accbom "
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from accbom ", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select * from item " & "where name = 'PURCHASE OF GOODS'"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select * from item " & "where name = 'PURCHASE OF GOODS'", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "select challan_serial,party_code,blf_doc_no,bill_no,bill_date,bill_amt,db_doc_no,debit_amt " & _
        "from blh " & "where acc_send_date is not null " & "  and blf_doc_no is not null " & _
        "  and (xflag is null or xflag = ' ')" & "  and to_char(bill_date ,'yyyymm') >= '201804' " & _
        "order by blf_doc_no"
    Set rs_30 = New ADODB.Recordset
    rs_30.Open "select challan_serial,party_code,blf_doc_no,bill_no,bill_date,bill_amt,db_doc_no,debit_amt " & _
        "from blh " & "where acc_send_date is not null " & "  and blf_doc_no is not null " & _
        "  and (xflag is null or xflag = ' ')" & "  and to_char(bill_date ,'yyyymm') >= '201804' " & _
        "order by blf_doc_no", cn_30, adOpenDynamic, adLockOptimistic
End Sub

Private Sub Proc_018491f0()
    gCon.BeginTrans
    gCon.CommitTrans
End Sub

Private Sub QueryData_18493f0()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    mField_a0 = "select * from control " & "where series = 'MRP-U'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from control " & "where series = 'MRP-U'", gCon, adOpenDynamic, adLockOptimistic
    cbo_prog_name.Text = rs_1c!prog_name
    If 1 = rs_1c!prog_name Then
        mField_fc = 65535
    End If
End Sub

Private Sub Proc_01849800()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_d4 As Variant
    mField_a0 = "select * from blh " & "where challan_serial = '" & "'"
    Set rs_28 = New ADODB.Recordset
    MsgBox "Do You Transfer Data For BLF-NO : " & ctl_38c.Reset, 36, "Confirmation"
    If Format(vVar_d4, "yyyymmdd") > Format(0, "yyyymmdd") Then
        MsgBox "Please Check A/c Year", 64, "Wrong A/c Year"
    End If
    mField_100 = 0
    MsgBox "Party Code Not Present In A/c Master", 64, "Message"
    mField_100 = "Party Code Not Present In A/c Master"
    mField_f4 = 0
    mField_f4 = 0x570e78
End Sub

Private Sub Proc_0184c1c0()
    Dim rs_50 As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_2c As String
    Dim sVar_38 As String
    Dim sVar_3c As String
    Dim sVar_40 As String
    Dim vVar_80 As Variant
    mField_d8 = "PU"
    sVar_2c = "D"
    sVar_24 = "C"
    mField_dc = GetSeries()
    mField_100 = vVar_80
    MsgBox "Party Not Found In Account" & vVar_80 & "Data Not Transfer To Account", 64, "Data Mismatch"
    mField_100 = vVar_80
    mField_e8 = 0
    Call PostLedgerVoucher()
    If mField_fc <> 0 Then
        mField_a0 = "select sum(bil_qnty)bilqty from bll " & "where challan_serial = '" & "'"
        Set rs_50 = New ADODB.Recordset
    End If
    mField_a0 = "select * from billhist " & "where bt = '" & mField_d8 & "' " & "  and tran_type = '" & "' " & _
        "  and vchno = '" & "'"
    Set rs_50 = New ADODB.Recordset
    If 0 > 0 Then
        sVar_40 = "-"
        sVar_3c = "MRPTRDISC"
    End If
    If 0 > ("" - 0) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTREXC"
    End If
    If 0 > 0 Then
        If 0x570e78 = UCase(Left(mField_f4, 3)) Then
            If 4 = Left(mField_f4, 3) Then
                sVar_40 = 0x4f9a8c
            Else
                If 0 = Left(mField_f4, 3) Then
                    sVar_40 = 0x4f9a8c
                Else
                    If 15 = Left(mField_f4, 3) Then
                        sVar_40 = 0x4f9a8c
                    Else
                        sVar_40 = 0x4f9a8c
                        If 3 = Left(mField_f4, 3) Then
                            sVar_40 = 0x4f9a8c
                        Else
                            sVar_40 = 0x4f9a8c
                        End If
                    End If
                End If
            End If
        End If
        sVar_3c = "MRPTRTAXC"
    End If
    If 0 > Left(mField_f4, 3) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTRSURC"
    End If
    If 0 > Left(mField_f4, 3) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTRADDT"
    End If
    If 0 > Left(mField_f4, 3) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTRPACK"
    End If
    If 0 > Left(mField_f4, 3) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTRINSU"
    End If
    If 0 > Left(mField_f4, 3) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTROCTRO"
    End If
    If 0 > Left(mField_f4, 3) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTREDU"
    End If
    If 0 > Left(mField_f4, 3) Then
        sVar_40 = 0x4f9a8c
        sVar_3c = "MRPTRSERT"
    End If
    sVar_38 = mField_e4
    mField_a0 = "select distinct a.rec_no,a.item_code,a.bil_rate,bil_qnty,a.item_code||'-'||b.name itemname,b.unit " & _
        "from bll a, imm b " & "where challan_serial = '" & ctl_384.Value & "' " & _
        "  and a.item_code = b.item_code "
    Set rs_50 = New ADODB.Recordset
    Do
        mField_a0 = "select * from item " & "where name = '" & Left(0, 40) & "'"
        Set rs_50 = New ADODB.Recordset
        mField_a0 = "select * from unitmst " & "where unit = '" & "'"
        Set rs_50 = New ADODB.Recordset
    Loop
    Call PostLedgerVoucher()
    mField_d8 = "CN"
    sVar_2c = "C"
    sVar_24 = "D"
    mField_dc = GetSeries()
    mField_a0 = "select * from item " & "where name = 'PURCHASE OF GOODS'"
    Set rs_50 = New ADODB.Recordset
    MsgBox "Party Not Found In Account" & "Data Not Transfer To Account", 64, "Data Mismatch"
    mField_e8 = 0
    Call PostLedgerVoucher()
    mField_a0 = "select * from billhist " & "where bt = '" & "CN" & "' " & "  and tran_type = '" & "' " & _
        "  and vchno = '" & "'"
    Set rs_50 = New ADODB.Recordset
    Call PostLedgerVoucher()
End Sub

Private Sub AddRecord_185a390(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant)
    mField_7c.MoveFirst
    mField_80.Find "addons = " & 0!no_1
    mField_70.AddNew
    mField_70!bt = mField_d8
    mField_70!id_no = mField_dc
    mField_70!VchNo = cbo_VchNo
    mField_70!Type = pArg2
    mField_70!addons = mField_80!addons
    mField_70!uom = pArg4
    mField_70!amount = pArg3
    mField_70!acc_code = mField_e4
    mField_70!tran_type = mField_44!tran_type
    mField_70!Line = mField_44
    mField_70.Update
    If mField_70!acc_code <> 0 Then
        If pArg2 = "-" Then
        Else
            Call PostLedgerVoucher()
        End If
    End If
End Sub
