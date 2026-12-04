VERSION 5.00
Begin VB.Form frmBookTransfer
   Caption         =   "frmBookTransfer"
   Begin VB.CommandButton cmd_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.ComboBox cbo_VchNo
   End
   Begin VB.TextBox txt_32c
   End
   Begin VB.TextBox txt_330
   End
   Begin VB.ComboBox cbo_334
   End
End
Attribute VB_Name = "frmBookTransfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBookTransfer (Forms/System_Admin_And_Company/frmBookTransfer.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 13)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_68 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_88 As Variant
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

Private Sub Proc_01885280()
    mRsAux.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
End Sub

Private Sub QueryData_1885740()
    Dim sSqlQuery As String
    Call OpenRecordset(mRsCheck, gSql)
    sSqlQuery = "select a.tran_type,c.name,a.id_no,a.vchno,a.vchdate,a.refno,a.refdate,b.name,a.tran_amt "
    sSqlQuery = "where a.acc_code = b.acc_code "
    sSqlQuery = "order by format(vchdate,'yyyymmdd'),vchno,refno"
End Sub

Private Sub Proc_01886a60()
    Dim vVar_24 As Variant
    If mRsCheck.RecordCount > 0 Then
        Me = vVar_24
        mRs.MoveFirst
        mRs.Find "tran_type = '" & vVar_24 & "'"
        If mRs.EOF = -1 Then
            MsgBox "Invalid Transaction Type", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub SaveRecord_18878f0()
    Dim sSqlQuery As String
    gCon.BeginTrans
    gCon.Execute gSql
    If mSql = "PU" Then
        gCon.Execute gSql
    Else
        gCon.Execute gSql
    End If
    gCon.Execute gSql
    mRsAux!no_1 = (mRsAux!no_1 + 1)
    mRsAux.Update
    gCon.CommitTrans
    MsgBox "Data Save", 0
    sSqlQuery = "where bt = '"
    sSqlQuery = "where bt2 = '"
End Sub

Private Sub PrintReport_188d800()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_1dc As String
    Call Proc_00703b80()
    mField_4c = gDefaultTranType
    sVar_1dc = gDefaultTranType
    If gDefaultTranType = "Sales" Then
    Else
        If gDefaultTranType = "Purchase" Then
        Else
            If gDefaultTranType = "Debit Note" Then
            Else
                If gDefaultTranType = "Credit Note" Then
                    mSql = "DN"
                End If
            End If
        End If
    End If
    Set rs_28 = New ADODB.Recordset
    rs_28.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    ctl_340.ReportFileName = 0x4f783c
    Set rs_28 = New ADODB.Recordset
    rs_28.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    ctl_344.ReportFileName = 0x4f783c
    ctl_338.ReportFileName = "tran_type"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    ctl_33c.ReportFileName = "Acc_code"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    sSqlQuery = "Select * from trantype "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,name"
    sSqlQuery = "Select * from accmst "
    sSqlQuery = "where (acc_type <= '04' or acc_type = '51' or acc_type = '52') "
    sSqlQuery = "order by name"
    sSqlQuery = "where (acc_type = '02' or acc_type = '01' "
    sSqlQuery = "where (acc_type = '"
    sSqlQuery = "where grp_flag <> 'Y' "
    sSqlQuery = "Select * from inf "
    sSqlQuery = "order by  format(vchdate,'yyyymmdd'),bt,tran_type,vchno,format(entry_date,'yyyymmddhhmmss'),format(vchdate,'yyyymmdd'),bt,tran_type,vchno"
End Sub

Private Sub Proc_0188ead0()
    If Not ("" = Trim(cbo_VchNo)) Then
        cbo_VchNo.Text = Trim(cbo_VchNo)
        If Len(cbo_VchNo.Text) <> 8 Then
            cbo_VchNo.Text = cbo_VchNo & cbo_VchNo.Text
        End If
        mRsTemp.MoveFirst
        mRsTemp.Find "id_no = '" & mField_54 & "'"
        If mRsTemp.EOF = -1 Then
            cbo_VchNo.Text = Trim(cbo_VchNo)
            If Len(cbo_VchNo.Text) <> 8 Then
                cbo_VchNo.Text = cbo_VchNo & cbo_VchNo.Text
            End If
            mRsTemp.MoveFirst
            mRsTemp.Find "tran_type = '" & mRs!tran_type & "'"
            mRsTemp.Find "vchno = '" & cbo_VchNo.Text & "'"
            If mRsTemp.EOF = -1 Then
                MsgBox "Voucher Not Found", 64, "Message"
            Else
            End If
        End If
    End If
End Sub

Private Sub Proc_0188f540()
    cbo_VchNo.Text = mRsTemp!VchNo
    mField_54 = mRsTemp!id_no
End Sub

Private Sub AddRecord_188f7b0()
    Dim sSqlQuery As String
    Dim sVar_1c8 As String
    sVar_1c8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsAux!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1) & mField_58
        If Len(cbo_no_1.Text) <> 9 Then
            cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
            Call OpenRecordsetCon(mField_48, gSql, gCon)
            If Not (mField_48.RecordCount) Then
                mField_48.AddNew
                mField_48!bt = mRsAux!bt
                mField_48!tran_type = mRsAux!tran_type
                mField_48!ser_val = Format(Date, "yyyymm")
                mField_48!no_1 = 0
                mField_48.Update
            End If
            Call OpenRecordsetCon(mField_48, gSql, gCon)
            If Not (mField_48.RecordCount) Then
                mField_48.AddNew
                mField_48!bt = mRsAux!bt
                mField_48!tran_type = mRsAux!tran_type
                mField_48!ser_val = Format(Date, "yymmdd")
                mField_48!no_1 = 0
                mField_48.Update
            End If
        End If
    End If
    sSqlQuery = "select * from trantypeser "
    sSqlQuery = "where bt = '"
End Sub
