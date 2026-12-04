VERSION 5.00
Begin VB.Form frmImi
   Caption         =   "frmImi"
   Begin VB.Label lbl_2fc
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_31c
   End
End
Attribute VB_Name = "frmImi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmImi (Forms/Transactions_Textile_Mill_JobWork/frmImi.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_10c As Variant
Private mField_174 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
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

Private Sub Proc_0093dfa0()
    If Not ("" = Trim(mshf_31c)) Then
        mRsTemp.MoveFirst
        MsgBox "Party Not Found", 64, "Message"
        mRs.Find "acc_code = '" & mshf_31c!acc_code & "'"
    End If
End Sub

Private Sub QueryData_93e460()
    mField_44 = "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as millname,a.totpcs,a.totmtr,a.recpcs,a.recmtr " & _
        "from issuemst a, accmst b " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.millcode = b.acc_code " & "  and a.itemcode = " & mshf_31c.Value & " " & _
        "order by a.issuedocno"
    Call OpenRecordset(mRsAux, "select a.Issuedocno,a.issuedocdate,a.chlnno,a.chlndate,a.lotno,b.name as millname,a.totpcs,a.totmtr,a.recpcs,a.recmtr " & _
        "from issuemst a, accmst b " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_318.Text, "yyyymmdd") & "' and '" & Format(Date, "yyyymmdd") & "' " & _
        "  and a.millcode = b.acc_code " & "  and a.itemcode = " & mshf_31c.Value & " " & _
        "order by a.issuedocno")
    If Not (mRsAux.RecordCount) Then
        MsgBox "No Data For Inquiry", 64, "Message"
    End If
End Sub

Private Sub Proc_00940a20()
    Dim vVar_b0 As Variant
    If 0x1893160 = 0x18931f4 Then
        Do
            If 0x1893150 = vVar_b0 Then
                If "CBOACCHEAD" = UCase(lbl_2fc) Then
                    mRsTemp.MoveFirst
                End If
            End If
        Loop
    End If
    MsgBox "Party Not Found", 64, "Message"
    mRs.Find "acc_code = '" & mshf_31c!acc_code & "'"
End Sub

Private Sub PrintReport_9412f0()
    Dim vVar_50 As Variant
    Call Proc_00703b80()
    mField_44 = "Select * from accmst " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "order by name")
    mField_44 = "Select * from Item " & "order by name"
    Call OpenRecordset(mRsTemp, "Select * from Item " & "order by name")
    mshf_31c.Value = vVar_50
    mshf_31c.ReportFileName = "itemcode"
End Sub

Private Sub QueryData_941640()
    mField_44 = "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & " " & "order by srno"
    Call OpenRecordset(mRsCheck, "select srno,mtr from issuedet " & "where issuedocno = " & CStr(Val(0)) & _
        " " & "order by srno")
End Sub
