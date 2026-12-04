VERSION 5.00
Begin VB.Form frmProduction
   Caption         =   "frmProduction"
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_tran_type
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.TextBox txt_itemcode
   End
End
Attribute VB_Name = "frmProduction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmProduction (Forms/Transactions_Textile_Mill_JobWork/frmProduction.frm)
' SQL/ADO Procs : 16 (Total Procedures in Binary: 26)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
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
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub AddRecord_cb12b0()
    mRsAux!uid = mField_4c
    mRsAux!prod_doc_no = cbo_no_1.Text
    mRsAux!Prod_Date = ctl_318
    mRsAux!itemcode = txt_itemcode.Value
    mRsAux!Prod_Qty = Val(cbo_tran_type.Text)
    mRsAux!Yarn_Qty = Val(cbo_304.Text)
    mRsAux!Wastage_Qty = Val(cbo_300.Text)
    mRs.Execute "Delete * from ItemTrn where bt='PR' and doc_no='" & cbo_no_1.Text & "'"
    mRsTemp.AddNew
    mRsTemp!uid = mField_4c
    mRsTemp!id_no = cbo_no_1.Text
    mRsTemp!itemcode = txt_itemcode.Value
    mRsTemp!bt = "IS"
    mRsTemp!tran_date = Format(ctl_318, "dd/MM/yyyy")
    mRsTemp!doc_no = cbo_no_1.Text
    mRsTemp!tran_qty = Val(cbo_tran_type.Text)
    mRsTemp!tran_qty_nos = Val(cbo_tran_type.Text)
    mRsTemp!tran_type = "02"
    mRsTemp!doc_date = Format(ctl_318, "dd/MM/yyyy")
    mRsCheck.Find "itemcode=" & txt_itemcode.Value
    mRsTemp!acc_code = mRsCheck!acc_code
    mRsTemp.Update
    mRsAux.Update
End Sub

Private Sub Proc_00cb23a0()
    Dim sVar_28 As String
    Dim vVar_2c As Variant
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        mRsCheck.MoveFirst
        cbo_no_1.Text = 0
        mRsCheck.Find "ITEMCODE="
        cbo_tran_type.Text = 0
        cbo_304.Text = 0
        cbo_300.Text = 0
        Call Proc_00707b50()
        If mRsAux.RecordCount <> 94 Then
        Else
            MsgBox CStr(mRsAux.RecordCount) & " :  " & vVar_2c, 48, "Error.."
        End If
    End If
End Sub

Private Sub Proc_00cb3ad0()
    mRsAux.MoveFirst
    mRsAux.Find "Prod_Doc_No='" & ctl_320.Value & "'"
End Sub

Private Sub AddRecord_cb3d40()
    Dim rs_14 As ADODB.Recordset
    Dim sSql_1c As String
    If mField_48 = 0x4f52a8 Then
        sSql_1c = "select * from control where prog_name='PRODUCTION'"
        Set rs_14 = New ADODB.Recordset
        Call OpenRecordsetCon(rs_14, "select * from control where prog_name='PRODUCTION'", 0)
        If rs_14 = 0 Then
            Set rs_14 = New ADODB.Recordset
        End If
        If rs_14 = 0 Then
            Set rs_14 = New ADODB.Recordset
        End If
        If rs_14 = 0 Then
            Set rs_14 = New ADODB.Recordset
        End If
        rs_14.AddNew
        Set rs_14 = New ADODB.Recordset
        rs_14!Prog_name = "PRODUCTION"
        Set rs_14 = New ADODB.Recordset
        rs_14!Series = "Y"
        Set rs_14 = New ADODB.Recordset
        rs_14!no_1 = 0
        Set rs_14 = New ADODB.Recordset
        rs_14!no_2 = 0
        Set rs_14 = New ADODB.Recordset
        rs_14.Update
        Set rs_14 = New ADODB.Recordset
        cbo_no_1.Text = Trim(Format((rs_14!no_1 + 1), "#########0"))
        Set rs_14 = New ADODB.Recordset
        cbo_no_1.Text = Trim(Format((cbo_no_1!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        If Len(cbo_no_1.Text) <> 9 Then
            cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
        End If
        Set rs_14 = New ADODB.Recordset
        rs_14.Close
    End If
End Sub

Private Sub Proc_00cb49f0()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_48 = 0x4f52a8
    mRsCheck.MoveFirst
    If gVar_18930f6 <> 0 Then
        mRs.BeginTrans
    End If
End Sub

Private Sub Proc_00cb4db0()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_48 = "Edit"
    If gVar_18930f6 <> 0 Then
        mRs.BeginTrans
    End If
End Sub

Private Sub DeleteRecord_cb4f40()
    MsgBox "Are you sure want to delete this record ?", 4
    If Me <> 0 Then
        mRsAux.Delete
        mRs.Execute "Delete * from ItemTrn where bt='PR' and doc_no='" & cbo_no_1.Text & "'"
    End If
End Sub

Private Sub Proc_00cb5170()
    mField_48 = "INQ."
    If gVar_18930f6 <> 0 Then
        mRs.RollbackTrans
    End If
    Call Proc_0070dd40(ctl_324, 0)
End Sub

Private Sub AddRecord_cb5290()
    Dim sVar_14 As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If mField_48 = 0x4f52a8 Then
                mRsAux.AddNew
                mRs.Execute "update  control set no_1=" & CStr(Val(cbo_no_1.Text)) & _
                    " where prog_name='PRODUCTION'"
                sVar_14 = mField_48
                mField_48 = "INQ."
                MsgBox "Data Saved", 0
            Else
            End If
            mField_48 = "INQ."
            If gVar_18930f6 <> 0 Then
                mRs.CommitTrans
            End If
            Call Proc_0070dd40(ctl_324, 0)
        End If
    End If
End Sub

Public Sub isValidForm()
    If Me <> 0 Then
        MsgBox "Invalid Qty or Value", 0
    Else
    End If
End Sub

Private Sub Proc_00cb5990()
    mField_48 = "INQ."
    mRsAux.MoveFirst
End Sub

Private Sub Proc_00cb5b50()
    mField_48 = "INQ."
End Sub

Private Sub Proc_00cb5d70()
    mField_48 = "INQ."
End Sub

Private Sub Proc_00cb5f90()
    mField_48 = "INQ."
    mRsAux.MoveLast
End Sub

Private Sub Proc_00cb6800()
    Call OpenConnection()
    mField_48 = 0x5311c4
End Sub

Public Sub ResetForm()
    Dim sSql_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    sSql_18 = "select * from production "
    Call OpenRecordsetCon(mRsAux, "select * from production ", mRs)
    ctl_320.ReportFileName = "Prod_Doc_No"
    sSql_18 = "select * from item"
    Call OpenRecordsetCon(mRsCheck, "select * from item", mRs)
    txt_itemcode.ReportFileName = "itemcode"
    sSql_18 = "select * from ItemTrn"
    Call OpenRecordsetCon(mRsTemp, "select * from ItemTrn", mRs)
    mField_48 = "INQ."
    If Not (mRsAux.RecordCount) Then
        mRsAux.MoveLast
    End If
    If Not mRsAux.EOF Then
        sVar_1c = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub Proc_00cb6e90(ByRef pArg1 As Variant)
    mRs.Close
End Sub
