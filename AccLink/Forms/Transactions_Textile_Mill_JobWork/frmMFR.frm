VERSION 5.00
Begin VB.Form frmMFR
   Caption         =   "frmMFR"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_314
   End
   Begin MSComCtl2.DTPicker dtp_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.TextBox txt_ordqty
   End
   Begin VB.ComboBox cbo_id_no
   End
   Begin VB.ComboBox cbo_doc_no
   End
   Begin VB.TextBox txt_doc_date
   End
   Begin VB.TextBox txt_okQty
   End
   Begin VB.TextBox txt_rejqty
   End
   Begin VB.TextBox txt_bt
   End
End
Attribute VB_Name = "frmMFR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMFR (Forms/Transactions_Textile_Mill_JobWork/frmMFR.frm)
' SQL/ADO Procs : 22 (Total Procedures in Binary: 38)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_6e As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_7e As Variant
Private mField_80 As Variant
Private mField_82 As Variant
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
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_13042c0()
    If Not ("" = Trim(ctl_358.Value)) Then
        mField_48.MoveFirst
        mField_48.Find "name = '" & ctl_358.Value & "'"
        MsgBox "Finish And Row Item Can Not Be Same", 64, "Message"
    Else
        If mField_70 = 0x4f52a8 Then
            mField_60 = "select * " & "from mr " & "where itemcode = " & ctl_358.Value & " "
            Call OpenRecordset(mField_44, "select * " & "from mr " & "where itemcode = " & ctl_358.Value & " ")
            ctl_34c.WindowTitle = 1
            Do
                If Not mField_48.EOF Then
                    If Not mField_48.EOF Then
                        ctl_34c.WindowTitle = mField_4c
                        ctl_34c.Value = mField_4c!Name
                        ctl_34c.Value = "O = Other"
                        ctl_34c.Value = Format(mField_44!req_qnty, "####0.000")
                        ctl_34c.Value = mField_4c!itemcode
                    End If
                    mField_44.MoveNext
                End If
            Loop
        End If
    End If
End Sub

Private Sub Proc_013055b0()
    If Not ("" = Trim(ctl_350.Value)) Then
        mField_4c.MoveFirst
        mField_4c.Find "name = '" & ctl_350.Value & "'"
        If mField_4c.EOF Then
            Do
                MsgBox "Invalid Item", 64, "Message"
            Loop
        End If
        If mField_80 = 0 Then
            dtp_318.Value = 0
        End If
    End If
End Sub

Private Sub Proc_01305ad0()
    If mField_70 = 0x4f52a8 Then
        cbo_id_no.Text = GetSeries()
        mField_68 = Trim(mSql!Series)
    End If
End Sub

Public Sub cboTranType_Validate()
    Dim sVar_30 As String
    mField_54.MoveFirst
    mField_54.Find "name = '" & txt_bt.Value & "'"
    If mField_54.EOF = -1 Then
        MsgBox "Invalid Transaction Type", 64, "Message"
    Else
        sVar_30 = "cboTranType_Validate"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_1306830()
    mField_60 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty " & _
        "from mp3 a, item b, trantype c " & "where a.itemcode = b.itemcode " & "  and a.bt = '" & _
        IIf(0, "IS", "RC") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type "
    If ctl_344.Value <> "" Then
        mField_60 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty " & _
            "from mp3 a, item b, trantype c " & "where a.itemcode = b.itemcode " & "  and a.bt = '" & _
            IIf(0, "IS", "RC") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_344.Value & "' "
    End If
    If ctl_348.Value <> "" Then
        mField_60 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty " & _
            "from mp3 a, item b, trantype c " & "where a.itemcode = b.itemcode " & "  and a.bt = '" & _
            IIf(0, "IS", "RC") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_344.Value & "' " & "  and a.itemcode = " & ctl_348.Value & " "
    End If
    If cbo_300.Text <> "" Then
        mField_60 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty " & _
            "from mp3 a, item b, trantype c " & "where a.itemcode = b.itemcode " & "  and a.bt = '" & _
            IIf(0, "IS", "RC") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
            "  and a.tran_type = '" & ctl_344.Value & "' " & "  and a.itemcode = " & ctl_348.Value & " " & _
            "  and trim(vchno) = '" & Trim(cbo_300.Text) & "' "
    End If
    mField_60 = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty " & _
        "from mp3 a, item b, trantype c " & "where a.itemcode = b.itemcode " & "  and a.bt = '" & _
        IIf(0, "IS", "RC") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & ctl_344.Value & "' " & "  and a.itemcode = " & ctl_348.Value & " " & _
        "  and trim(vchno) = '" & Trim(cbo_300.Text) & "' " & "order by format(vchdate,'yyyymmdd'),vchno"
    Call OpenRecordset(mRsTemp, "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,b.name,a.ordqty,a.okqty " & _
        "from mp3 a, item b, trantype c " & "where a.itemcode = b.itemcode " & "  and a.bt = '" & _
        IIf(0, "IS", "RC") & "' " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.tran_type = '" & ctl_344.Value & "' " & "  and a.itemcode = " & ctl_348.Value & " " & _
        "  and trim(vchno) = '" & Trim(cbo_300.Text) & "' " & "order by format(vchdate,'yyyymmdd'),vchno")
End Sub

Private Sub Proc_01307c50()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mRsTemp.RecordCount > 0 Then
        mField_54.MoveFirst
        mField_54.Find "tran_type = '" & vVar_24 & "'"
        If mField_54.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmMFR", "Proc_01307c50", Err.Number, Err.Description)
End Sub

Private Sub Proc_01308550()
    If "Y" <> mField_54!type_flag Then
        MsgBox "Outside Entry Not Allowed In A/c", 64, "Message"
    End If
End Sub

Private Sub PrintReport_1308760(ByRef pArg1 As Variant)
    Dim vVar_60 As Variant
    If 0x1893150 = pArg1 Then
        If "CBOFITEM" = UCase(vVar_60) Then
            mField_84 = 65535
            MsgBox "Do You Want To Add New Item ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                Call Proc_00708900()
                mField_48.Requery
                ctl_358.ReportFileName = "Itemcode"
                mField_4c.Requery
                ctl_350.ReportFileName = "Itemcode"
            End If
        End If
    End If
End Sub

Private Sub Form_Load_1308e70()
    Dim rs_1c As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    mField_64 = "Production"
    Call CheckUserFormRights()
    mField_60 = "select * from ItemTrn " & "where bt = '" & IIf(0, "IS", "RC") & "' " & "order by doc_no,tran_type"
    Call OpenRecordsetCon(mField_5c, "select * from ItemTrn " & "where bt = '" & IIf(0, "IS", "RC") & "' " & _
        "order by doc_no,tran_type", gCon)
    mField_60 = "select * from mp3 " & "where bt = '" & IIf(0, "IS", "RC") & "' " & "order by tran_type,vchno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from mp3 " & "where bt = '" & IIf(0, "IS", "RC") & "' " & _
        "order by tran_type,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_60 = "select * from item order by name"
    Call OpenRecordset(mField_48, "select * from item order by name")
    ctl_358.ReportFileName = "Itemcode"
    mField_60 = "select * from item order by name"
    Call OpenRecordset(mField_4c, "select * from item order by name")
    ctl_350.ReportFileName = "Itemcode"
    mField_60 = "select * from control"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from control", gCon, adOpenDynamic, adLockOptimistic
    rs_1c.Find "Prog_name = 'PR'"
    If rs_1c.EOF Then
        rs_1c.AddNew
        rs_1c!prog_name = "IS"
        rs_1c.Update
        rs_1c.Requery
    End If
    mField_60 = "Select * from trantype " & "where bt = '" & IIf(0, "IS", "RC") & "' " & "order by bt,name"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from trantype " & "where bt = '" & IIf(0, "IS", "RC") & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    txt_bt.ReportFileName = 0x4f783c
    ctl_344.ReportFileName = "tran_type"
    ctl_348.ReportFileName = "itemcode"
    ctl_34c.WindowTitle = 1
    ctl_34c.Value = "Row Item"
    ctl_34c.Value = "Type"
    ctl_34c.Value = "Per/Qty"
    ctl_34c.Value = "Item Code"
    ctl_34c.Value = "Issue qty."
    ctl_34c.Value = 3570
    ctl_34c.Value = 1460
    ctl_34c.Value = 1000
    ctl_34c.Value = 0
    ctl_34c.Value = 1365
    If Not (rs_1c.RecordCount) Then
        rs_1c.MoveLast
    End If
    mField_70 = "INQ."
    Call Proc_00705630()
    If Not rs_1c.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_6c = 65535
End Sub

Private Sub Proc_0130aaa0()
    MsgBox "Do You Want To Delete Current Record ? ", 36, "DELETE ?"
    If MsgBox "Do You Want To Delete Current Record ? ", 36, "DELETE ?" <> 6 Then
        mField_54.MoveFirst
        mField_54.Find "tran_type = '" & "'"
        If mField_54.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub Proc_0130bb20()
    If mField_80 = 1 Then
        ctl_34c.Value = ctl_350.Value
        ctl_34c.Value = dtp_318.Value
        ctl_34c.Value = cbo_31c.Text
        ctl_34c.Value = ctl_350.Value
        ctl_34c.Value = cbo_314.Text
        Do
            If 39 <= ctl_34c Then
                ctl_34c.Value = ctl_34c.Value
            End If
        Loop
    End If
    mField_7e = 1
    ctl_34c.WindowTitle = 1
    Do
        If ctl_34c.Value <> ctl_350.Value Then
            ctl_34c.Value = ctl_350.Value
            ctl_34c.Value = dtp_318.Value
            ctl_34c.Value = cbo_31c.Text
            ctl_34c.Value = ctl_350.Value
            ctl_34c.Value = cbo_314.Text
        End If
    Loop
    If -1 = 0 Then
        mField_7e = 1
        ctl_34c.WindowTitle = 1
        ctl_34c.Value = ctl_350.Value
        ctl_34c.Value = dtp_318.Value
        ctl_34c.Value = cbo_31c.Text
        ctl_34c.Value = ctl_350.Value
        ctl_34c.Value = cbo_314.Text
    End If
    dtp_318.Value = 15
    cbo_31c.Text = ""
    cbo_314.Text = ""
End Sub

Private Sub AddRecord_130e760()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_doc_no.Text = Trim(Format((mField_54!no_1 + 1), "#########0"))
        cbo_doc_no.Text = Trim(cbo_doc_no) & mField_68
        cbo_doc_no.Text = cbo_doc_no & Trim(cbo_doc_no)
    End If
    mField_60 = "select * from trantypeser " & "where bt = '" & cbo_doc_no & "' " & "  and tran_type = '" & _
        cbo_doc_no!tran_type & "' " & "  and ser_val = '" & Format(txt_doc_date.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_58, "select * from trantypeser " & "where bt = '" & cbo_doc_no & "' " & _
        "  and tran_type = '" & cbo_doc_no!tran_type & "' " & "  and ser_val = '" & _
        Format(txt_doc_date.Text, "yyyymm") & "'", gCon)
    If Not (mField_58.RecordCount) Then
        mField_58.AddNew
        mField_58!bt = mField_54!bt
        mField_58!tran_type = mField_54!tran_type
        mField_58!ser_val = Format(txt_doc_date.Text, "yyyymm")
        mField_58!no_1 = 0
        mField_58.Update
    End If
    mField_60 = "select * from trantypeser " & "where bt = '" & mField_58!no_1 & "' " & _
        "  and tran_type = '" & mField_58!tran_type & "' " & "  and ser_val = '" & _
        Format(txt_doc_date.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_58, "select * from trantypeser " & "where bt = '" & mField_58!no_1 & "' " & _
        "  and tran_type = '" & mField_58!tran_type & "' " & "  and ser_val = '" & _
        Format(txt_doc_date.Text, "yymmdd") & "'", gCon)
    If Not (mField_58.RecordCount) Then
        mField_58.AddNew
        mField_58!bt = mField_54!bt
        mField_58!tran_type = mField_54!tran_type
        mField_58!ser_val = Format(txt_doc_date.Text, "yymmdd")
        mField_58!no_1 = 0
        mField_58.Update
    End If
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    mField_6e = 1
    Me = 0x4f52a8
    Call Proc_00705630()
    ctl_34c.WindowTitle = 1
    sVar_30 = "Add_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01311260()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_70 = "INQ."
    Call Proc_00705630()
    mField_6c = 65535
    Call Proc_0070dd40(ctl_33c, 0)
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    If "" = Trim(cbo_doc_no) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_24 = "00011000001"
        Call Proc_00706fc0()
        Me = "Edit"
        Call Proc_00705630()
        sVar_30 = "Edit_Pro"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01311b70()
    mField_70 = "INQ."
    mRs.MoveFirst
End Sub

Private Sub QueryData_1311da0()
    Dim sSqlQuery As String
    Dim sVar_1e8 As String
    Dim vVar_120 As Variant
    Dim vVar_70 As Variant
    Dim vVar_a0 As Variant
    If Not ("" = Trim(cbo_doc_no)) Then
        MsgBox "Do You Want To Delete Current Record " & cbo_doc_no & vVar_70 & "Voucher No. :  " & _
            vVar_a0, 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & cbo_doc_no & vVar_70 & "Voucher No. :  " & vVar_a0, 36, "Confirmation" = 7 Then
            sVar_1e8 = gVar_18931dc
            If gVar_18931dc = "Y" Then
                If cbo_doc_no = Val(0) Then
                    If gVar_18931dc = 0x4f0e7c Then
                        mField_60 = vVar_120
                        Call OpenRecordsetCon(mField_58, vVar_120, gCon)
                        If vVar_70 = Val(Right(cbo_doc_no, 4)) Then
                            mField_60 = vVar_120
                            Call OpenRecordsetCon(mField_58, vVar_120, gCon)
                        End If
                    End If
                End If
            End If
        End If
    End If
    mField_70 = "INQ."
    mRs.MoveLast
    mField_70 = "INQ."
    sSqlQuery = "select * from trantypeser "
    sSqlQuery = "where bt = '"
End Sub

Private Sub SaveRecord_13137c0()
    Dim rs_48 As ADODB.Recordset
    Dim sVar_1c As String
    Dim sVar_30 As String
    Dim vVar_a0 As Variant
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_a0, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 10 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_doc_no) <> 10 Then
                MsgBox "Voucher No. Required", 64, "Message"
                cbo_doc_no.AddItem 0x1315549
                Do
                    Do
                        If Len(cbo_doc_no.Text) <> 8 Then
                            If Len(cbo_doc_no.Text) <> 8 Then
                                MsgBox "Voucher No. Not Valid", 64, "Message"
                                cbo_doc_no.AddItem -1
                            Else
                                If "" = Trim(txt_bt.Value) <> 10 Then
                                    MsgBox txt_bt.Value, 64, txt_bt.Value
                                Else
                                    sVar_1c = mField_70
                                    mField_60 = "Select * from mp3 " & "where bt = '" & _
                                        IIf(0, mField_54!tran_type, txt_bt.Value) & "' " & "  and vchno = '" & _
                                        cbo_doc_no.Text & "' " & "  and tran_type = '" & mField_54!tran_type & _
                                        "' " & "order by bt,tran_type,vchno"
                                    Set rs_48 = New ADODB.Recordset
                                    rs_48.Open "Select * from mp3 " & "where bt = '" & _
                                        IIf(0, mField_54!tran_type, txt_bt.Value) & "' " & "  and vchno = '" & _
                                        cbo_doc_no.Text & "' " & "  and tran_type = '" & mField_54!tran_type & _
                                        "' " & _
                                        "order by bt,tran_type,vchno", gCon, adOpenDynamic, adLockOptimistic
                                    MsgBox "Voucher No Already Exist" & mField_54!tran_type & _
                                        "Please Submit Another Voucher No ", 64, "Message"
                                End If
                            End If
                        End If
                    Loop
                Loop
                MsgBox "Please Enter Raw - Item Detail", 64, "Message"
                gCon.BeginTrans
                mSql!no_1 = Val(cbo_id_no.Text)
                mSql.Update
                mField_54!no_1 = Val(cbo_doc_no.Text)
                mField_58!no_1 = Val(Mid(cbo_doc_no, 7, 4))
                mField_58.Update
                gCon.BeginTrans
                sVar_30 = "11100111111"
                Call Proc_00706fc0()
                mField_70 = "INQ."
                gCon.CommitTrans
                mRs.MoveFirst
                mRs.Find "tran_type = '" & mField_54!tran_type & "'"
                mRs.Find "vchno = '" & cbo_doc_no.Text & "'"
                Call Proc_00705630()
                Call Proc_0070dd40(ctl_33c, 8)
            End If
        End If
    End If
End Sub

Private Sub AddRecord_1315560()
    Dim rs_20 As ADODB.Recordset
    mRs.AddNew
    mRs!bt = txt_bt.Value
    mRs!id_no = cbo_id_no.Text
    mRs!uid = mField_74
    mRs!VchNo = cbo_doc_no.Text
    mRs!vchdate = txt_doc_date.Text
    mRs!tran_type = mField_54!tran_type
    mRs!itemcode = mField_48!itemcode
    mRs!ordqty = Val(txt_ordqty.Text)
    mRs!okQty = Val(txt_okQty.Text)
    mRs!rejqty = Val(txt_rejqty.Text)
    mRs!Status = "D"
    mRs.Update
    mField_5c.AddNew
    mField_5c!id_no = cbo_id_no.Text
    mField_5c!uid = mField_74
    mField_5c!itemcode = mField_48!itemcode
    mField_5c!bt = txt_bt.Value
    mField_5c!tran_type = mField_54!tran_type
    mField_5c!tran_date = Date
    mField_5c!doc_no = cbo_doc_no.Text
    mField_5c!doc_date = txt_doc_date.Text
    mField_5c!old_bal = mField_48!cl_st
    mField_5c!tran_qty = Val(txt_okQty.Text)
    mField_5c!tran_qty1 = Val(txt_okQty.Text)
    If mField_64 = "Production" Then
        mField_5c!new_bal = (mField_48!cl_st + Val(txt_okQty.Text))
    Else
        mField_5c!new_bal = (mField_48!cl_st - Val(txt_okQty.Text))
    End If
    mField_5c!tran_qty_nos = Val(txt_okQty.Text)
    If mField_64 = "Production" Then
        mField_48!cl_st = (txt_okQty!cl_st + Val(txt_okQty.Text))
        mField_48!QtyMtrClStock = (mField_48!QtyMtrClStock + Val(txt_okQty.Text))
        mField_48!qtymtrpur = (mField_48!qtymtrpur + Val(txt_okQty.Text))
        mField_48!QtyPcsClStock = (mField_48!QtyPcsClStock + Val(txt_okQty.Text))
        mField_48!qtypcspur = (mField_48!qtypcspur + Val(txt_okQty.Text))
    Else
        mField_48!cl_st = (mField_48!cl_st - Val(txt_okQty.Text))
        mField_48!QtyMtrClStock = (mField_48!QtyMtrClStock - Val(txt_okQty.Text))
        mField_48!qtymtrpur = (mField_48!qtymtrpur - Val(txt_okQty.Text))
        mField_48!QtyPcsClStock = (mField_48!QtyPcsClStock - Val(txt_okQty.Text))
        mField_48!qtypcspur = (mField_48!qtypcspur - Val(txt_okQty.Text))
    End If
    mField_48.Update
    mField_60 = "select * from mp9 " & "where bt = '" & mRs!bt & "' " & "  and vchno = '" & mRs!VchNo & "' " & _
        "  and tran_type = '" & mRs!tran_type & "'"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from mp9 " & "where bt = '" & mRs!bt & "' " & "  and vchno = '" & mRs!VchNo & "' " & _
        "  and tran_type = '" & mRs!tran_type & "'", gCon, adOpenDynamic, adLockOptimistic
    mField_7c = 1
    Do
        rs_20.AddNew
        rs_20!bt = txt_bt.Value
        rs_20!id_no = cbo_id_no.Text
        rs_20!uid = mField_74
        rs_20!VchNo = cbo_doc_no.Text
        rs_20!tran_type = mField_54!tran_type
        rs_20!itemcode = ctl_34c.Value
        rs_20!req_qnty = Val(ctl_34c.Value)
        rs_20!totqty = Val(ctl_34c.Value)
        rs_20!issuqty = Val(ctl_34c.Value)
        rs_20!Status = "D"
        rs_20.Update
        mField_4c.MoveFirst
        mField_4c.Find "itemcode = " & CStr(Val(ctl_34c.Value))
        mField_5c.AddNew
        mField_5c!id_no = cbo_id_no.Text
        mField_5c!uid = mField_74
        mField_5c!itemcode = mField_4c!itemcode
        mField_5c!bt = "RC"
        mField_5c!tran_type = mField_54!tran_type
        mField_5c!tran_date = Date
        mField_5c!doc_no = cbo_doc_no.Text
        mField_5c!doc_date = txt_doc_date.Text
        mField_5c!old_bal = mField_4c!cl_st
        mField_5c!tran_qty = Val(ctl_34c.Value)
        mField_5c!tran_qty1 = Val(ctl_34c.Value)
        mField_5c!new_bal = (mField_4c!cl_st - Val(ctl_34c.Value))
        mField_5c!tran_qty_nos = Val(ctl_34c.Value)
        mField_5c.Update
        mField_4c!cl_st = (mField_4c!cl_st - Val(ctl_34c.Value))
        mField_4c!QtyMtrClStock = (mField_4c!QtyMtrClStock - Val(ctl_34c.Value))
        mField_4c!qtymtrpur = (mField_4c!qtymtrpur - Val(ctl_34c.Value))
        mField_4c!QtyPcsClStock = (mField_4c!QtyPcsClStock - Val(ctl_34c.Value))
        mField_4c!qtypcspur = (mField_4c!qtypcspur - Val(ctl_34c.Value))
        mField_4c.Update
        mField_7c = 1
    Loop
End Sub

Private Sub DeleteRecord_131aae0()
    Dim vVar_50 As Variant
    Dim vVar_a0 As Variant
    Dim vVar_e0 As Variant
    mField_60 = "delete from ItemTrn " & "where (bt = '" & vVar_50 & "' or bt = 'IS')" & "  and doc_no = '" & _
        vVar_a0 & "' " & "  and tran_type = '" & vVar_e0 & "' "
End Sub

Private Sub QueryData_131c370()
    Dim rs_1c As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_90 As Variant
    Dim vVar_d0 As Variant
    sVar_18 = "10000000001"
    Call Proc_00706fc0()
    mField_70 = "INQ."
    MsgBox "Transection Type Not Define", 64, "Message"
    mField_60 = "select * from mp9 " & "where bt = '" & "Transection Type Not Define" & "' " & _
        "  and vchno = '" & vVar_90 & "' " & "  and tran_type = '" & vVar_d0 & "'"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from mp9 " & "where bt = '" & "Transection Type Not Define" & "' " & _
        "  and vchno = '" & vVar_90 & "' " & "  and tran_type = '" & vVar_d0 & _
        "'", gCon, adOpenDynamic, adLockOptimistic
    ctl_34c.WindowTitle = 1
    Do
        If Not rs_1c.EOF Then
            mField_4c.MoveFirst
            If Not rs_1c.EOF Then
                ctl_34c.WindowTitle = mField_4c
                ctl_34c.Value = rs_1c!Name
                ctl_34c.Value = "O = Other"
                ctl_34c.Value = Format(rs_1c!req_qnty, "####0.000")
                ctl_34c.Value = mField_4c!itemcode
                ctl_34c.Value = Format(rs_1c!issuqty, "####0.000")
            End If
            rs_1c.MoveNext
        End If
    Loop
    Call Proc_00707b50()
End Sub

Private Sub Proc_0131e670()
    If "" = Trim(ctl_35c) Then
    Else
        mRs.Find "tran_type = '" & ctl_35c!tran_type & "'"
        mRs.Find "vchno = '" & ctl_35c.Value & "'"
        If mRs.EOF = -1 Then
            mRs.MoveFirst
            mRs.Find "tran_type = '" & mField_54!tran_type & "'"
            mRs.Find "vchno = '" & ctl_35c.Value & "'"
            If mRs.EOF = -1 Then
                MsgBox "Voucher Not Found", 64, "Message"
            Else
            End If
        End If
        Call Proc_0070dd40(ctl_33c, 0)
    End If
End Sub
