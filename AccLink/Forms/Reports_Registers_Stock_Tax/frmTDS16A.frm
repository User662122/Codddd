VERSION 5.00
Begin VB.Form frmTDS16A
   Caption         =   "frmTDS16A"
End
Attribute VB_Name = "frmTDS16A"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTDS16A (Forms/Reports_Registers_Stock_Tax/frmTDS16A.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00fd42c0()
    Dim sSqlQuery As String
    mField_56 = gCompName
    sSqlQuery = "Name and Address Of the Person  | TDS Circle where  | Name And Address Of the person"
End Sub

Private Sub Proc_00fd5480()
    Call Proc_007069f0(0, 1)
    mField_56 = 53
    mField_4c = "Certified that a sum of "
    Call Proc_00711b20()
    mField_4c = "Certified that a sum of " & UCase("Certified that a sum of ") & " ONLY"
    mField_56 = "Certified that a sum of " & UCase("Certified that a sum of ") & " ONLY"
End Sub

Private Sub QueryData_fd5b60()
    Dim sVar_1c As String
    Dim sVar_24 As String
    Dim sVar_2c As String
    Dim vVar_1c As Variant
    mField_4c = "select * from company "
    Call OpenRecordset(mField_44, "select * from company ")
    mField_4c = "select * from tds " & "where tds_no between '" & ctl_30c.Value & "' and '" & ctl_308.Value & _
        "' " & "order by tds_no,format(cr_date,'yyyymmdd')"
    Call OpenRecordset(mRsTemp, "select * from tds " & "where tds_no between '" & ctl_30c.Value & "' and '" & _
        ctl_308.Value & "' " & "order by tds_no,format(cr_date,'yyyymmdd')")
    sVar_1c = 0x544b08
    Call GetPrintSetup()
    mSql = vVar_1c
    Do
        If Not mRsTemp.EOF Then
            mField_58 = mRsTemp!tds_no
            mField_4c = "select * from accmst " & "where acc_code = '" & mRsTemp!acc_code & "'"
            Call OpenRecordset(mRs, "select * from accmst " & "where acc_code = '" & mRsTemp!acc_code & "'")
            mField_4c = "select * from addr " & "where acc_code = '" & mRsTemp!acc_code & "'"
            Call OpenRecordset(mRsCheck, "select * from addr " & "where acc_code = '" & mRsTemp!acc_code & "'")
            mField_48.MoveFirst
            mField_6c = mRsTemp!nat_of_pay
            Do
                If mRsTemp!nat_of_pay = mRsTemp!tds_no Then
                    sVar_1c = "######0.00"
                    Call Proc_00705fd0()
                    sVar_24 = "######0.00"
                    Call Proc_00705fd0()
                    sVar_2c = "#0.00"
                    Call Proc_00705fd0()
                End If
            Loop
        End If
        sVar_1c = "######0.00"
        Call Proc_00705fd0()
        sVar_24 = "######0.00"
        Call Proc_00705fd0()
    Loop
    MsgBox "Print Over", 0
End Sub

Private Sub QueryData_fd7630()
    Dim rs_18 As ADODB.Recordset
    Call Proc_00703b80()
    mField_4c = "select distinct tds_no from tds "
    Call OpenRecordset(mRsTemp, "select distinct tds_no from tds ")
    mRsTemp.MoveLast
    mField_4c = "select grp_code,name from accmst"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select grp_code,name from accmst", gCon, adOpenDynamic, adLockOptimistic
    mField_4c = "select * from tds_section order by nat_of_pay"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from tds_section order by nat_of_pay", gCon, adOpenDynamic, adLockOptimistic
End Sub
