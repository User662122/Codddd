VERSION 5.00
Begin VB.Form frmTds_Chq
   Caption         =   "frmTds_Chq"
   Begin VB.Label lbl_300
   End
End
Attribute VB_Name = "frmTds_Chq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTds_Chq (Forms/Reports_Registers_Stock_Tax/frmTds_Chq.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_3e As Variant
Private mField_54 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_a4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_1134630()
    mRsAux = "update tds " & "set chq_no = '" & ctl_304.Text & "'" & "    chq_amt = " & ctl_308.Text & " " & _
        "where nat_of_pay = '" & ctl_310.Value & "' " & "  and bank_code = '" & ctl_310.Value & "' " & _
        "  and challan_no = '" & ctl_310.Value & "' " & "  and format(challan_date,'yyyymmdd') = '" & _
        Format(0, "yyyymmdd") & "' "
    gCon.Execute "update tds " & "set chq_no = '" & ctl_304.Text & "'" & "    chq_amt = " & ctl_308.Text & _
        " " & "where nat_of_pay = '" & ctl_310.Value & "' " & "  and bank_code = '" & ctl_310.Value & "' " & _
        "  and challan_no = '" & ctl_310.Value & "' " & "  and format(challan_date,'yyyymmdd') = '" & _
        Format(0, "yyyymmdd") & "' "
    mRs.Requery
End Sub

Private Sub QueryData_1134ff0()
    Call Proc_00703b80()
    mRsAux = "select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt,chq_no,chq_amt " & _
        "from tds " & "group by nat_of_pay,bank_code,challan_no,challan_date,chq_no,chq_amt"
    Call OpenRecordset(mRs, "select nat_of_pay,bank_code,challan_no,challan_date,sum(tds_amt) as tdsamt,chq_no,chq_amt " & _
        "from tds " & "group by nat_of_pay,bank_code,challan_no,challan_date,chq_no,chq_amt")
End Sub

Private Sub Proc_01135120()
    Do
        If Me <= Me Then
            mRsCheck = 3
        End If
    Loop
    mField_3e = ctl_310
End Sub

Private Sub Proc_01135550()
    ctl_310.WindowTitle = 1
    ctl_310.Value = "Nat.Of Pay"
    ctl_310.Value = "Bank Code"
    ctl_310.Value = "Chln.No"
    ctl_310.Value = "Chln.Dt"
    ctl_310.Value = "TDS.Amt"
    ctl_310.Value = "Chq.NO."
    ctl_310.Value = "Chq.Amt"
    Do
        If Not mRs.EOF Then
            ctl_310.WindowTitle = ctl_310.WindowTitle
            ctl_310.Value = mRs!nat_of_pay
            ctl_310.Value = mRs!bank_code
            ctl_310.Value = mRs!challan_no
            ctl_310.Value = Format(mRs!challan_date, "dd-mmm-yyyy")
            ctl_310.Value = Format(mRs!tdsamt, "########0.00")
            ctl_310.Value = mRs!chq_no
            ctl_310.Value = mRs!chq_amt
            mRs.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_011365b0()
    If mField_3e > 0 Then
        Do
            If ctl_310 <= ctl_310 Then
                mRsCheck = 3
            End If
        Loop
    End If
End Sub
