VERSION 5.00
Begin VB.Form frmRptRecVsSal
   Caption         =   "frmRptRecVsSal"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_saldocno
   End
End
Attribute VB_Name = "frmRptRecVsSal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRptRecVsSal (Forms/Reports_Registers_Stock_Tax/frmRptRecVsSal.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_100 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_74 As Variant
Private mField_76 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_bbfcd0()
    Dim vVar_28 As Variant
    Dim vVar_58 As Variant
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\RecVsSal.rpt"
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'" & gDbPassword
    CrystalReport1.Value = vVar_58
    CrystalReport1.WindowState = 2
    CrystalReport1.Value = vVar_58
    CrystalReport1.Value = vVar_28
    CrystalReport1.Value = vVar_58
    CrystalReport1.Destination = 0
    CrystalReport1.Action = 1
End Sub

Private Sub Proc_00bc0580()
    Call Proc_00703b80()
End Sub

Private Sub AddRecord_bc07d0()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_180 As Variant
    Set rs_20 = New ADODB.Recordset
    gCon.Execute "Delete * from YarnRecVsSal"
    mField_4c = "select * from YarnRecVsSal"
    Call OpenRecordset(rs_20, "select * from YarnRecVsSal")
    mField_4c = "select * from RecDet " & "where format(recdocdate,'yyyymmdd') between '" & _
        Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' " & "order by RecDocNo,SrNo"
    Call OpenRecordset(rs_20, "select * from RecDet " & "where format(recdocdate,'yyyymmdd') between '" & _
        Format(0, "yyyymmdd") & "' and '" & Format(0, "yyyymmdd") & "' " & "order by RecDocNo,SrNo")
    mField_64 = 0
    Do
        If rs_20.RecordCount Then
            If (Str(rs_20!recdocno) + rs_20!SRNO) <> (Str(0) + Str(mField_74)) Then
                mField_64 = 0
                mField_4c = "Select * from SalDet where RecDocNo =" & "  and Rec_SrNo = " & rs_20!recdocno & _
                    " order by SalDocNo, SrNo"
                Call OpenRecordset(rs_20, "Select * from SalDet where RecDocNo =" & "  and Rec_SrNo = " & _
                    rs_20!recdocno & " order by SalDocNo, SrNo")
                mField_76 = 65535
                mField_60 = 1
                Do
                    If 1 <= vVar_180 Then
                        If 65535 = 0 Then
                            rs_20.AddNew
                        End If
                        mField_4c = "Select * from Salmst where saldocNo = " & rs_20!saldocno
                        Call OpenRecordset(mRsTemp, "Select * from Salmst where saldocNo = " & rs_20!saldocno)
                        mField_4c = "Select * from accmst where acc_code = '" & mRsTemp!acc_code & "'"
                        Call OpenRecordset(mRsAux, "Select * from accmst where acc_code = '" & _
                            mRsTemp!acc_code & "'")
                        rs_20!saldocno = mRsTemp!serialno
                        rs_20!SalDocDate = rs_20!SalDocDate
                        rs_20!SalPcs = rs_20!qty
                        rs_20!SalNetWgt = rs_20!NetWgt
                        rs_20.Update
                        rs_20.MoveNext
                        mField_60 = rs_20
                    End If
                Loop
            End If
            If Not (rs_20.RecordCount) Then
                rs_20.Update
            End If
        End If
        rs_20.MoveNext
    Loop
End Sub
