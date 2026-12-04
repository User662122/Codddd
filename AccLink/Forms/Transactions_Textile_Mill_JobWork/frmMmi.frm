VERSION 5.00
Begin VB.Form frmMmi
   Caption         =   "frmMmi"
   Begin VB.Label lbl_2fc
   End
End
Attribute VB_Name = "frmMmi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMmi (Forms/Transactions_Textile_Mill_JobWork/frmMmi.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_10c As Variant
Private mField_174 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0093a070()
    If Not ("" = Trim(ctl_31c)) Then
        mRs.MoveFirst
        mRs.Find "name = '" & ctl_31c.Value & "'"
        If mRs.EOF = -1 Then
            MsgBox "Party Not Found", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_93a360()
    mRsTemp = "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,a.totpcs,a.totmtr,a.recpcs,a.recmtr " & _
        "from issuemst a, item b " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = '" & ctl_31c.Value & "' " & _
        "order by a.issuedocno"
    Call OpenRecordset(mRsAux, "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,a.totpcs,a.totmtr,a.recpcs,a.recmtr " & _
        "from issuemst a, item b " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = '" & ctl_31c.Value & "' " & _
        "order by a.issuedocno")
    If Not (mRsAux.RecordCount) Then
        MsgBox "No Data For Inquiry", 64, "Message"
    End If
End Sub

Private Sub PrintReport_93cde0()
    Call Proc_00703b80()
    mRsTemp = "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & _
        "order by name")
    ctl_31c.ReportFileName = "acc_code"
End Sub

Private Sub QueryData_93d130()
    mRsTemp = "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & " " & "order by srno"
    Call OpenRecordset(mRsCheck, "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & _
        " " & "order by srno")
End Sub
