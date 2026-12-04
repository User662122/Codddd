VERSION 5.00
Begin VB.Form frmTDSEF
   Caption         =   "frmTDSEF"
End
Attribute VB_Name = "frmTDSEF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTDSEF (Forms/Reports_Registers_Stock_Tax/frmTDSEF.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub QueryData_1136890()
    Dim sVar_2c As String
    mField_48 = "select * from company "
    Call OpenRecordset(mField_44, "select * from company ")
    mField_48 = "select distinct challan_no from tds "
    Call OpenRecordset(0, "select distinct challan_no from tds ")
    mField_48 = "select sum(tds_amt) as TDS_AMT " & "from tds "
    Call OpenRecordset(0, "select sum(tds_amt) as TDS_AMT " & "from tds ")
    mField_48 = "select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt, chq_amt " & _
        "from tds " & "group by nat_of_pay,bank_code,challan_no,challan_date,chq_amt"
    Call OpenRecordset(mRsCheck, "select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt, chq_amt " & _
        "from tds " & "group by nat_of_pay,bank_code,challan_no,challan_date,chq_amt")
    mField_48 = "select a.* from addr a, tds b " & "where a.acc_code = b.acc_code"
    Call OpenRecordset(mRsAux, "select a.* from addr a, tds b " & "where a.acc_code = b.acc_code")
    mField_48 = "select a.* from AccMst a, tds b " & "where a.acc_code = b.acc_code"
    Call OpenRecordset(mRs, "select a.* from AccMst a, tds b " & "where a.acc_code = b.acc_code")
    sVar_2c = 0x544b08
    Call GetPrintSetup()
    mField_4c = 0x544b08
    Do
        If Not mRsCheck.EOF Then
            mRsCheck.MoveNext
        End If
    Loop
    mField_48 = "select nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date,sum(cr_amt) as cramt,sum(tds_amt) as tdsamt " & _
        "from tds " & "group by nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date"
    Call OpenRecordset(mRsCheck, "select nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date,sum(cr_amt) as cramt,sum(tds_amt) as tdsamt " & _
        "from tds " & "group by nat_of_pay,Acc_Code,tds_rate,bank_code,challan_no,challan_date,cr_date")
    mRsCheck.MoveFirst
    Do
        If Not mRsCheck.EOF Then
            mRsAux.MoveFirst
            mRsAux.Find "acc_code = '" & mRsCheck!acc_code & "'"
            mRs.MoveFirst
            mRs.Find "acc_code = '" & mRsCheck!acc_code & "'"
            mRsCheck.MoveNext
        End If
    Loop
    MsgBox "Print Over", 0
End Sub

Private Sub Proc_01139c50()
    Call Proc_00703b80()
End Sub
