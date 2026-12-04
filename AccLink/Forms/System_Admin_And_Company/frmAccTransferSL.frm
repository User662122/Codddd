VERSION 5.00
Begin VB.Form frmAccTransferSL
   Caption         =   "frmAccTransferSL"
   Begin VB.ComboBox cbo_300
   End
   Begin VB.Label lbl_304
   End
   Begin VB.ComboBox cbo_no_1
   End
End
Attribute VB_Name = "frmAccTransferSL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAccTransferSL (Forms/System_Admin_And_Company/frmAccTransferSL.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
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
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub Proc_01829c20()
    mSql.MoveFirst
    MsgBox "Please Select A/c Name From Selection List", 64, "Invalid A/c"
    mField_d0 = ctl_350!acc_code
End Sub

Private Sub Proc_0182a1e0()
    mField_88.MoveFirst
    MsgBox "Invalid TAX CODE", 64, "Message"
End Sub

Private Sub Proc_0182a4d0()
    mField_44.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
    cbo_no_1.Text = Trim(Format((ctl_33c!no_1 + 1), "#########0"))
    cbo_no_1.Text = Trim(cbo_no_1)
    If Len(cbo_no_1.Text) <> 9 Then
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
End Sub

Private Sub PrintReport_182ab40()
    Dim cn_2c As ADODB.Connection
    Dim rs_2c As ADODB.Recordset
    mField_c4 = "SL"
    mField_dc = 0x570744
    mField_d8 = cbo_300.Text
    Set cn_2c = New ADODB.Connection
    cn_2c.CommandTimeout = 0
    cn_2c.CursorLocation = adUseClient
    mField_8c = "SERVER=himora;DRIVER={Microsoft ODBC for Oracle};UID=" & cbo_300.Text & ";PWD=" & 0x570744
    cn_2c.Open "SERVER=himora;DRIVER={Microsoft ODBC for Oracle};UID=" & cbo_300.Text & ";PWD=" & 0x570744
    mField_8c = "Select * from trantype " & "where bt = '" & "SL" & "' " & "order by bt,name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "Select * from trantype " & "where bt = '" & "SL" & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from taxcode order by taxcode"
    Call OpenRecordsetCon(mField_88, "select * from taxcode order by taxcode", gCon)
    ctl_34c.ReportFileName = "Taxcode"
    mField_8c = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_350.ReportFileName = "Acc_code"
    mField_8c = "select * from control " & "where left(prog_name,5) = 'MRPTR'"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from control " & _
        "where left(prog_name,5) = 'MRPTR'", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from control "
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from control ", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from inf " & "where bt = '" & "SL" & "'"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from inf " & "where bt = '" & "SL" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from eff " & "where bt = '" & "SL" & "'"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from eff " & "where bt = '" & "SL" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from pth " & "where bt = '" & "SL" & "'"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from pth " & "where bt = '" & "SL" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from ptl " & "where bt = '" & "SL" & "'"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from ptl " & "where bt = '" & "SL" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from pthl " & "where bt = '" & "SL" & "'"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from pthl " & "where bt = '" & "SL" & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from addons"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from addons", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from accmst " & "order by acc_code"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from accmst " & "order by acc_code", gCon, adOpenDynamic, adLockOptimistic
    ctl_344.ReportFileName = "acc_code"
    mField_8c = "select * from addr " & "order by acc_code"
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from addr " & "order by acc_code", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from accbom "
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from accbom ", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select * from item " & "where name = 'Item-1'"
    If cbo_300.Text <> "NKMRP" Then
        mField_8c = "select * from item " & "where name = 'LABOUR'"
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select * from item " & "where name = 'LABOUR'", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = "select desp_no,desp_date,party_code,grand_amt,discount_amt,packing_amt,sgst_amt,cgst_amt,igst_amt,net_amt " & _
        "from odh " & "where (purge is null or purge = ' ') " & _
        "  and to_char(desp_date ,'yyyymm') >= '201404' " & " " & _
        "order by to_char(desp_date ,'yyyymmdd'),desp_no "
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "select desp_no,desp_date,party_code,grand_amt,discount_amt,packing_amt,sgst_amt,cgst_amt,igst_amt,net_amt " & _
        "from odh " & "where (purge is null or purge = ' ') " & _
        "  and to_char(desp_date ,'yyyymm') >= '201404' " & " " & _
        "order by to_char(desp_date ,'yyyymmdd'),desp_no ", cn_2c, adOpenDynamic, adLockOptimistic
End Sub

Private Sub Proc_0182c140()
    gCon.BeginTrans
    gCon.CommitTrans
End Sub

Private Sub Proc_0182c760()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_d4 As Variant
    mField_8c = "select * from odh " & "where desp_no = '" & "'"
    Set rs_28 = New ADODB.Recordset
    MsgBox "Do You Transfer Data For DESP.NO: " & ctl_354.Reset, 36, "Confirmation"
    If Format(vVar_d4, "yyyymmdd") > Format(0, "yyyymmdd") Then
        MsgBox "Please Check A/c Year", 64, "Wrong A/c Year"
    End If
    MsgBox "Party Code Not Present In A/c Master", 64, "Message"
    mField_e0 = 0
    mField_e0 = 0x570e78
End Sub

Private Sub Proc_0182e940()
    Dim rs_4c As ADODB.Recordset
    Dim sVar_1c As String
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim sVar_34 As String
    Dim sVar_38 As String
    Dim vVar_80 As Variant
    mField_c4 = "SL"
    sVar_24 = "C"
    sVar_1c = "D"
    mField_c8 = GetSeries()
    MsgBox "Party Not Found In Account" & vVar_80 & "Data Not Transfer To Account", 64, "Data Mismatch"
    mField_d4 = 0
    Call PostLedgerVoucher()
    mField_8c = "select * from billhist " & "where bt = '" & mField_c4 & "' " & "  and tran_type = '" & "' " & _
        "  and vchno = '" & "'"
    Set rs_4c = New ADODB.Recordset
    If 0 > 0 Then
        sVar_38 = "-"
        sVar_34 = "MRPTRDISC"
    End If
    If 0 > 0 Then
        sVar_38 = 0x4f9a8c
        sVar_34 = "MRPTREXC"
    End If
    If 0 > 0 Then
        If 0x570e78 = UCase(Left(mField_e0, 3)) Then
            If 4 = Left(mField_e0, 3) Then
                sVar_38 = 0x4f9a8c
            Else
                If 0 = Left(mField_e0, 3) Then
                    sVar_38 = 0x4f9a8c
                Else
                    If 15 = Left(mField_e0, 3) Then
                        sVar_38 = 0x4f9a8c
                    Else
                        sVar_38 = 0x4f9a8c
                        If 3 = Left(mField_e0, 3) Then
                            sVar_38 = 0x4f9a8c
                        Else
                            sVar_38 = 0x4f9a8c
                        End If
                    End If
                End If
            End If
        End If
        sVar_34 = "MRPTRTAXC"
    End If
    If 0 > Left(mField_e0, 3) Then
        sVar_38 = 0x4f9a8c
        sVar_34 = "MRPTRPACK"
    End If
    If 0 > "select * from billhist " & "where bt = '" & mField_c4 & "' " & "  and tran_type = '" Then
        sVar_38 = "-"
        sVar_34 = "MRPTRINSU"
    End If
    If 0 > Left(mField_e0, 3) Then
        sVar_38 = 0x4f9a8c
        sVar_34 = "MRPTRSGST"
    End If
    If 0 > Left(mField_e0, 3) Then
        sVar_38 = 0x4f9a8c
        sVar_34 = "MRPTRCGST"
    End If
    If 0 > Left(mField_e0, 3) Then
        sVar_38 = 0x4f9a8c
        sVar_34 = "MRPTRIGST"
    End If
    sVar_30 = mField_d0
    Call PostLedgerVoucher()
End Sub

Private Sub AddRecord_1836400(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant)
    mField_80.MoveFirst
    mField_84.Find "addons = " & 0!no_1
    mField_74.AddNew
    mField_74!bt = mField_c4
    mField_74!id_no = mField_c8
    mField_74!VchNo = cbo_no_1
    mField_74!Type = pArg2
    mField_74!addons = mField_84!addons
    mField_74!uom = pArg4
    mField_74!amount = pArg3
    mField_74!acc_code = mField_84!acc_code_sl
    mField_74!tran_type = mField_44!tran_type
    mField_74!Line = mField_44
    mField_74.Update
    If mField_74!acc_code <> 0 Then
        If pArg2 = "-" Then
        Else
            Call PostLedgerVoucher()
        End If
    End If
End Sub
