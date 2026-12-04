VERSION 5.00
Begin VB.Form frmJobReceipt
   Caption         =   "frmJobReceipt"
   Begin VB.ComboBox cbo_Receipt_refNo
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.ComboBox cbo_receiptno
   End
   Begin VB.ComboBox cbo_328
   End
   Begin VB.TextBox txt_itemcode
   End
End
Attribute VB_Name = "frmJobReceipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmJobReceipt (Forms/Transactions_Textile_Mill_JobWork/frmJobReceipt.frm)
' SQL/ADO Procs : 20 (Total Procedures in Binary: 32)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub AddRecord_c89920()
    Dim sSqlQuery As String
    mRsAux!uid = mField_5c
    mRsAux!billno = ctl_338.Value
    mRsAux!ReceiptDT = Format(ctl_33c, "dd/MM/yyyy")
    mRsAux!receiptno = cbo_receiptno.Text
    mRsAux!Receipt_refNo = cbo_Receipt_refNo.Text
    txt_itemcode.ReportFileName = "Itemcode"
    mField_48.AddNew
    mField_48!uid = mField_5c
    mField_48!id_no = cbo_receiptno.Text
    mField_48!itemcode = txt_itemcode.Value
    mField_48!bt = 0x4fbcf8
    mField_48!tran_date = Format(ctl_33c, "dd/MM/yyyy")
    mField_48!doc_no = cbo_receiptno.Text
    mField_48!tran_qty = IIf(0, Val(cbo_320.Text), Val(cbo_31c.Text))
    mField_48!tran_qty1 = IIf(0, Val(cbo_31c.Text), Val(cbo_320.Text))
    mField_48!tran_qty_nos = Val(cbo_31c.Text)
    mField_48!tran_type = "02"
    mField_48!doc_date = Format(ctl_33c, "dd/MM/yyyy")
    mField_44.Find "itemcode=" & txt_itemcode.Value
    mField_48.Update
    mRsTemp.Update
    mField_44!cl_st = ("update item set cl_st = cl_st - " & "bt = 'JR' and doc_no='" & _
        cbo_Receipt_refNo.Text & "'" & " " & "where itemcode = " + IIf(0, Val("itemcode=" & _
        txt_itemcode.Value), Val(cbo_320.Text)))
    mField_44.Update
    sSqlQuery = "Delete * from ItemTrn where bt='JR' and doc_no='"
End Sub

Public Sub Issue_Data_assign()
    Dim rs_18 As ADODB.Recordset
    mRsTemp.MoveFirst
    Call OpenRecordsetCon(rs_18, "select a.billno as billno,a.billdt as billdt,a.ret_qty as ret_qty,a.FullyReceived,b.name as itemname,c.name as partyname,a.qty,a.value " & _
        " from jobissue a,item b,accmst c " & " where a.ITEM_CD=b.ItemCode and a.party_cd=c.Acc_code " & _
        " and a.BILLNO='" & ctl_338.Value & "'", mRs)
End Sub

Private Sub Proc_00c8cca0()
    Dim sVar_28 As String
    Dim vVar_2c As Variant
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    mRsTemp.MoveFirst
    mField_44.MoveFirst
    mRsTemp.Find "billno='" & "'"
    cbo_receiptno.Text = 0
    cbo_Receipt_refNo.Text = ""
    mField_44.Find "itemcode='" & "'"
    cbo_320.Text = 0
    cbo_31c.Text = 0
    cbo_318.Text = 0
    Call Proc_00707b50()
    If mRsAux.RecordCount <> 94 Then
    Else
        MsgBox CStr(mRsAux.RecordCount) & " :  " & vVar_2c, 48, "Error.."
    End If
End Sub

Private Sub Proc_00c8ebd0()
    mRsAux.MoveFirst
    mRsAux.Find "Receiptno='" & ctl_344.Value & "'"
End Sub

Private Sub Proc_00c8eed0()
    Dim sVar_14 As String
    If mRsTemp.RecordCount <= 0 Then
        MsgBox "There is no pending job.", 0
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        Call Proc_00705d30()
        mField_58 = 0x4f52a8
        If gVar_18930f6 <> 0 Then
            mRs.BeginTrans
        End If
    End If
End Sub

Private Sub Proc_00c8f500()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_58 = "Edit"
    If gVar_18930f6 <> 0 Then
        mRs.BeginTrans
    End If
End Sub

Private Sub PrintReport_c8f690()
    Dim sSqlQuery As String
    MsgBox "Are you sure want to delete this record ?", 4
    If Me <> 0 Then
        mRs.Execute gSql
        mField_44.Requery
        txt_itemcode.ReportFileName = "Itemcode"
        mField_44.Find "itemcode=" & txt_itemcode.Value
    End If
    sSqlQuery = "update item set cl_st = cl_st - "
    sSqlQuery = "where itemcode = "
    sSqlQuery = "Delete * from ItemTrn where bt='JR' and doc_no='"
End Sub

Private Sub Proc_00c90160()
    mField_58 = "INQ."
    If gVar_18930f6 <> 0 Then
        mRs.RollbackTrans
    End If
    Call Proc_0070dd40(ctl_348, 0)
End Sub

Private Sub AddRecord_c90280()
    Dim sVar_14 As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If mField_58 = 0x4f52a8 Then
                mRsAux.AddNew
                mRs.Execute "update  control set no_1=" & CStr(Val(cbo_receiptno.Text)) & _
                    " where prog_name='JOBRECEIPT'"
                sVar_14 = mField_58
                mField_58 = "INQ."
                MsgBox "Data Saved", 0
            Else
            End If
            mField_58 = "INQ."
            If gVar_18930f6 <> 0 Then
                mRs.CommitTrans
            End If
            Call Proc_0070dd40(ctl_348, 0)
        End If
    End If
End Sub

Public Sub isValidForm()
    If Me <> 0 Then
        MsgBox "Invalid Qty or Value", 0
    Else
    End If
End Sub

Private Sub Proc_00c90990()
    mField_58 = "INQ."
    mRsAux.MoveFirst
End Sub

Private Sub Proc_00c90b50()
    mField_58 = "INQ."
End Sub

Private Sub Proc_00c90d70()
    mField_58 = "INQ."
End Sub

Private Sub Proc_00c90f90()
    mField_58 = "INQ."
    mRsAux.MoveLast
End Sub

Private Sub Proc_00c91200()
    If "" = Trim(txt_itemcode.Value) Then
    Else
        mField_44.MoveFirst
        MsgBox "Item Name Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub PrintReport_c91760(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg1 = gVar_1893180 Then
        If "DCBRET_ITEMCODE" = UCase("") Then
            MsgBox "Do You Want To Add New Item ?", 36, "Selection"
            If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                mField_44.Requery
                txt_itemcode.ReportFileName = "Itemcode"
            Else
                If pArg2 = 4 Then
                    Call Proc_007074d0()
                End If
                If pArg2 = 2 Then
                    Call Proc_007074d0()
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00c920e0()
    Call OpenConnection()
    mField_58 = 0x4f52a8
End Sub

Public Sub ResetForm()
    Dim sSql_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    sSql_18 = "select * from JOBReceipt"
    Call OpenRecordsetCon(mRsAux, "select * from JOBReceipt", mRs)
    ctl_344.ReportFileName = "ReceiptNo"
    sSql_18 = "select * from JOBIssue"
    Call OpenRecordsetCon(mRsTemp, "select * from JOBIssue", mRs)
    ctl_338.ReportFileName = "billno"
    sSql_18 = "select * from item order by name"
    Call OpenRecordsetCon(mField_44, "select * from item order by name", mRs)
    txt_itemcode.ReportFileName = "itemcode"
    sSql_18 = "select * from ItemTrn"
    Call OpenRecordsetCon(mField_48, "select * from ItemTrn", mRs)
    mField_58 = "INQ."
    If Not (mRsAux.RecordCount) Then
        mRsTemp.MoveLast
    End If
    If Not mRsAux.EOF Then
        sVar_1c = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub Proc_00c92880(ByRef pArg1 As Variant)
    mRs.Close
End Sub

Private Sub AddRecord_c929e0()
    Dim rs_18 As ADODB.Recordset
    Dim sSql_1c As String
    If mField_58 = 0x4f52a8 Then
        sSql_1c = "select * from control where prog_name='JOBRECEIPT'"
        Set rs_18 = New ADODB.Recordset
        Call OpenRecordsetCon(rs_18, "select * from control where prog_name='JOBRECEIPT'", mRs)
        If rs_18 = 0 Then
            Set rs_18 = New ADODB.Recordset
        End If
        If rs_18.RecordCount <= 0 Then
            If rs_18 = 0 Then
                Set rs_18 = New ADODB.Recordset
            End If
            rs_18.AddNew
            Set rs_18 = New ADODB.Recordset
            rs_18!prog_name = "JOBRECEIPT"
            Set rs_18 = New ADODB.Recordset
            rs_18!no_1 = 0
            Set rs_18 = New ADODB.Recordset
            rs_18.Update
            Do
                If rs_18 = 0 Then
                    Set rs_18 = New ADODB.Recordset
                End If
                cbo_receiptno.Text = Trim(Format((rs_18!no_1 + 1), "#########0"))
                cbo_receiptno.Text = Trim(cbo_receiptno)
                If Len(cbo_receiptno.Text) <> 9 Then
                    cbo_receiptno.Text = cbo_receiptno & Trim(cbo_receiptno)
                End If
                Set rs_18 = New ADODB.Recordset
                rs_18.Close
            Loop
        End If
    End If
End Sub

Private Sub QueryData_c931f0()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    If Not ("" = Trim(cbo_receiptno)) Then
        If mField_58 = 0x4f52a8 Then
            cbo_receiptno.Text = Trim(Format(Val(cbo_receiptno.Text), "#########0"))
            cbo_receiptno.Text = Trim(cbo_receiptno)
            If Len(cbo_receiptno.Text) <> 9 Then
                cbo_receiptno.Text = cbo_receiptno & Trim(cbo_receiptno)
            End If
            Set rs_24 = New ADODB.Recordset
            rs_24.Open gSql, mRs, adOpenDynamic, adLockOptimistic
            If Not (rs_24.RecordCount) Then
                MsgBox "Job No. Already Entered", 64, "Message"
            End If
        End If
    End If
    sSqlQuery = "select * from jobreceipt "
    sSqlQuery = "WHERE receiptno = '"
End Sub
