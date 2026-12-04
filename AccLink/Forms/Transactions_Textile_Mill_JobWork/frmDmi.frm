VERSION 5.00
Begin VB.Form frmDmi
   Caption         =   "frmDmi"
   Begin VB.Label lbl_2fc
   End
End
Attribute VB_Name = "frmDmi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmDmi (Forms/Transactions_Textile_Mill_JobWork/frmDmi.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_174 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_936be0()
    mRsCheck = "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,c.name as millname,a.totpcs,a.totmtr " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "order by a.issuedocno"
    Call OpenRecordset(mRs, "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as itemname,c.name as millname,a.totpcs,a.totmtr " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "order by a.issuedocno")
    If Not (mRs.RecordCount) Then
        MsgBox "No Data For Inquiry", 64, "Message"
    Else
    End If
End Sub

Private Sub QueryData_9391c0()
    mRsCheck = "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & " " & "order by srno"
    Call OpenRecordset(mRsAux, "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & " " & _
        "order by srno")
End Sub
