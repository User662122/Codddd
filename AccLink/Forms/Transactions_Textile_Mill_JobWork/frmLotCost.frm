VERSION 5.00
Begin VB.Form frmLotCost
   Caption         =   "frmLotCost"
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmLotCost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmLotCost (Forms/Transactions_Textile_Mill_JobWork/frmLotCost.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_100 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5a As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_fc3180(ByRef pArg1 As Variant)
    Dim sVar_2c As String
    Dim vVar_e8 As Variant
    If pArg1 = 3 Then
    Else
        mField_54 = "delete from ldr1"
        gCon.Execute "delete from ldr1"
        mField_54 = "select * from ldr1"
        Call OpenRecordset(mField_4c, "select * from ldr1")
        Do
            If ctl_318.Value <> "Y" Then
                mField_4c.AddNew
                mField_4c!acc_code = ctl_318.Value
                mField_4c.Update
            End If
        Loop
        mField_54 = "delete from ldr2"
        gCon.Execute "delete from ldr2"
        mField_54 = "select * from ldr2"
        Call OpenRecordset(mSql, "select * from ldr2")
        Do
            If ctl_31c.Value <> "Y" Then
                mSql.AddNew
                mSql!itemcode = ctl_31c.Value
                mSql.Update
            End If
        Loop
        mField_4c.Requery
        mSql.Requery
        If mField_5a = 0 Then
        Else
            CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
            CrystalReport1.ReportFileName = App.Path & "\Reports\LotCost.rpt"
            CrystalReport1.Value = gConStr
            CrystalReport1.UserName = "admin"
            CrystalReport1.Password = App.Path & "\Reports\LotCost.rpt" & gDbPassword
            CrystalReport1.Value = vVar_e8
            CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
            CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
            CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & _
                gCompCity & "'"
            sVar_2c = 0x544430
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
End Sub

Private Sub DeleteRecord_fc45d0()
    mField_54 = "select a.* " & "from issuemst a, ldr1 b, ldr2 c " & "where a.receiptfin = 'Y' " & _
        "  and a.millcode = b.acc_code " & "  and a.itemcode = c.itemcode " & _
        "  and format(issuedocdate,'yyyymmdd') between '" & Format(ctl_300.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by a.itemcode,lotno"
    Call OpenRecordset(mRsAux, "select a.* " & "from issuemst a, ldr1 b, ldr2 c " & _
        "where a.receiptfin = 'Y' " & "  and a.millcode = b.acc_code " & "  and a.itemcode = c.itemcode " & _
        "  and format(issuedocdate,'yyyymmdd') between '" & Format(ctl_300.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "order by a.itemcode,lotno")
    MsgBox "No Data For Print", 64, "Message"
    Do
        mField_5a = 65535
        mField_54 = "delete from tmplotcost"
        mField_54 = "select * from tmplotcost"
        Call OpenRecordset(0, "select * from tmplotcost")
        mField_54 = "select a.*,b.mtr as FINMTR ,b.exc_amt " & "from receiptdet a, receiptMst b " & _
            "where a.issuedocno = " & " " & "  and a.receiptdocno = b.receiptdocno "
        Call OpenRecordset(mRsTemp, "select a.*,b.mtr as FINMTR ,b.exc_amt " & _
            "from receiptdet a, receiptMst b " & "where a.issuedocno = " & " " & _
            "  and a.receiptdocno = b.receiptdocno ")
    Loop
End Sub

Private Sub QueryData_fc5fa0()
    Call Proc_00703b80()
    mField_54 = "select * from AccMst where (Acc_type = '02' or Acc_type = '52') order by name"
    Call OpenRecordsetCon(mField_48, "select * from AccMst where (Acc_type = '02' or Acc_type = '52') order by name", gCon)
    mField_54 = "select * from Item order by name"
    Call OpenRecordsetCon(mRs, "select * from Item order by name", gCon)
End Sub

Private Sub Proc_00fc6170()
    ctl_31c.WindowTitle = 0
    ctl_31c.Value = 0
    ctl_31c.Value = 3200
    ctl_31c.Value = 0
    Do
        If Not mRs.EOF Then
            ctl_31c.WindowTitle = ctl_31c.WindowTitle
            ctl_31c.Value = mRs!itemcode
            ctl_31c.Value = mRs!Name
            ctl_31c.Value = ""
            mRs.MoveNext
        End If
    Loop
    ctl_318.WindowTitle = 0
    ctl_318.Value = 0
    ctl_318.Value = 3200
    ctl_318.Value = 0
    Do
        If Not mField_48.EOF Then
            ctl_318.WindowTitle = ctl_318.WindowTitle
            ctl_318.Value = mField_48!acc_code
            ctl_318.Value = mField_48!Name
            ctl_318.Value = ""
            mField_48.MoveNext
        End If
    Loop
End Sub
