VERSION 5.00
Begin VB.Form frmVatTrn
   Caption         =   "frmVatTrn"
End
Attribute VB_Name = "frmVatTrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmVatTrn (Forms/Reports_Registers_Stock_Tax/frmVatTrn.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 3)
' =============================================================================

Private mField_100 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_012fa960()
    Call Proc_00703b80()
End Sub

Private Sub AddRecord_12faa10()
    Dim sSqlQuery As String
    Dim vVar_30 As Variant
    Dim vVar_a8 As Variant
    If Format(vVar_a8, "yyyymm") > ctl_300.Text Then
        MsgBox "Invalid YYYYMM", 64, "Message"
    End If
    mField_58 = 0x68030009 & ctl_300.Value & "'"
    Call OpenRecordset(mRs, 0x68030009 & ctl_300.Value & "'")
    If Not (mRs.RecordCount) Then
        mField_58 = "select * from Vatmonth " & "where yyyymm = '200604'"
        Call OpenRecordset(mRsAux, "select * from Vatmonth " & "where yyyymm = '200604'")
        Do
            If Not mRsAux.EOF Then
                mRs.AddNew
                mRs!SRNO = mRsAux!SRNO
                mRs!yyyymm = vVar_30.Value
                mRs!Name = mRsAux!Name
                mRs!uflag = mRsAux!uflag
                mRs.Update
                mRsAux.MoveNext
            End If
        Loop
    End If
    mField_58 = 0x68030009 & ctl_300.Value & "'"
    gCon.Execute 0x68030009 & ctl_300.Value & "'"
    mField_58 = 0x68030009 & vVar_30.Value & "' " & "  and uflag = 1"
    Call OpenRecordset(mRs, 0x68030009 & vVar_30.Value & "' " & "  and uflag = 1")
    mField_58 = 0x68030009 & ctl_300.Value & "' " & "  and srno in (41,42,44)"
    Call OpenRecordset(mRsCheck, 0x68030009 & ctl_300.Value & "' " & "  and srno in (41,42,44)")
    mField_58 = 0x68030009 & vVar_30.Value & "' " & "  and srno in (50)"
    Call OpenRecordset(mRsTemp, 0x68030009 & vVar_30.Value & "' " & "  and srno in (50)")
    mField_58 = 0x68030009 & vVar_30.Value & "' " & "  and srno in (58,59)"
    Call OpenRecordset(mField_44, 0x68030009 & vVar_30.Value & "' " & "  and srno in (58,59)")
    mField_58 = 0x68030009 & vVar_30.Value & "' " & "  and srno in (61,62,63)"
    Call OpenRecordset(mField_48, 0x68030009 & vVar_30.Value & "' " & "  and srno in (61,62,63)")
    mField_58 = 0x68030009 & vVar_30.Value & "' " & "  and srno in (67,68,69,70)"
    Call OpenRecordset(mField_4c, 0x68030009 & vVar_30.Value & "' " & "  and srno in (67,68,69,70)")
    mField_58 = 0x68030009 & vVar_30.Value & "' " & "  and srno in (75,76)"
    Call OpenRecordset(mSql, 0x68030009 & vVar_30.Value & "' " & "  and srno in (75,76)")
    mField_58 = 0x68030009 & vVar_30.Value & "' " & "  and srno in (81,82,83,84)"
    Call OpenRecordset(mField_54, 0x68030009 & vVar_30.Value & "' " & "  and srno in (81,82,83,84)")
    sSqlQuery = "update vatmonth set field1 = 0,field2 = 0,field3 = 0,str1='',str2='' "
    sSqlQuery = "select srno,yyyymm,name as NAME,field1 as Rupees,field2,field3,str1,str2,uflag "
    sSqlQuery = "select srno,yyyymm,name as NAME,field1,field2,field3,str1 as [VALUE],str2,uflag "
    sSqlQuery = "select srno,yyyymm,name as NAME,field1 as Increase,field2 as Decrease,field3,str1,str2,uflag "
End Sub
