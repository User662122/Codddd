VERSION 5.00
Begin VB.Form frmItemPenIssue
   Caption         =   "frmItemPenIssue"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmItemPenIssue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmItemPenIssue (Forms/Transactions_Textile_Mill_JobWork/frmItemPenIssue.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4a As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_b1d4b0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_e4 As Variant
    Dim vVar_f4 As Variant
    If pArg1 = 3 Then
    Else
        gCon.Execute "delete from ldr1"
        If pArg1 = 2 Then
        Else
            CrystalReport1.DataFiles(0) = CrystalReport1
            CrystalReport1.ReportFileName = App
            CrystalReport1.Value = gConStr
            CrystalReport1.UserName = "admin"
            CrystalReport1.Password = App & gDbPassword
            mRsCheck = " and {issueMst.tran_type} = '01' "
            CrystalReport1.Value = vVar_e4
            mRsCheck = " and {issueMst.tran_type} = '02' "
            CrystalReport1.Value = vVar_f4
            CrystalReport1.SelectionFormula = "{issueMst.IssuedocDate} in date(" & _
                Format(ctl_320.Text, "yyyy,mm,dd") & ") to date(" & Format(ctl_31c.Text, "yyyy,mm,dd") & ")"
            sVar_28 = &H50F640
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
End Sub

Private Sub QueryData_b1e410()
    Call Proc_00703b80()
    mRsCheck = "select * from control"
    Call OpenRecordset(mRsAux, "select * from control")
    mSql = ""
    mField_54 = ""
    mRsAux.MoveFirst
    mField_54 = Trim(0!Series)
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'RECTRNTYPE'"
    If Not mRsAux.EOF Then
        mSql = Trim(mRsAux!Series)
    End If
End Sub

Private Sub QueryData_b1e930()
    Dim sVar_20 As String
    Dim vVar_1c4 As Variant
    Dim vVar_20 As Variant
    Dim vVar_2c As Variant
    Dim vVar_30 As Variant
    mRsCheck = "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & _
        "from issuemst a, item b, accmst c,issuedet d " & _
        "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
        "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & _
        "order by a.issuedocno,d.srno"
    mRsCheck = "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & _
        "where format(a.issuedocdate,'yyyymmdd') between '" & Format(vVar_2c.Value, "yyyymmdd") & "' and '" & _
        Format(vVar_30.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
        "  and a.millcode = c.acc_code " & "order by a.issuedocno"
    Call OpenRecordset(mRs, "select a.*,b.name as itemname,c.name as millname " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(vVar_2c.Value, "yyyymmdd") & "' and '" & Format(vVar_30.Value, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "order by a.issuedocno")
    sVar_20 = &H50F680
    Call GetPrintSetup()
    mRsTemp = &H50F680
    Do
        If Not mRs.EOF Then
            mField_44 = Format(mRs!issuedocno, "######0")
            Call Proc_00705520()
            mField_44 = vVar_20
            Call Proc_00705520()
            mField_44 = vVar_20
            Call Proc_00705520()
            mField_44 = Format(mRs!ChlnDate, "dd/mm/yy")
            Call Proc_00705520()
            mField_44 = vVar_1c4
            Call Proc_00705520()
            mField_44 = mRs!millname
            Call Proc_00705520()
            mField_44 = vVar_20
            sVar_20 = "####0"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_44 = vVar_1c4
            sVar_20 = "#######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_44 = vVar_1c4
            If 118 <> 1 Then
                Do
                    If mRs!issuedocno = mRs!issuedocno Then
                        mField_44 = ""
                        sVar_20 = "####0"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_44 = vVar_1c4
                        sVar_20 = "#######0.000"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_44 = vVar_1c4
                        mRs.MoveNext
                    End If
                Loop
            End If
        End If
    Loop
    mRs.MoveNext
    If mRs.EOF <> 1 Then
        mRsCheck = "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & _
            "from issuemst a, item b, accmst c,issuedet d " & _
            "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & _
            "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
            "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & _
            "order by c.name,a.issuedocno,d.srno"
    Else
        mRsCheck = "select a.*,b.name as itemname,c.name as millname " & _
            "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
            Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & _
            "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
            "order by c.name,a.issuedocno"
    End If
    Call OpenRecordset(mRs, "select a.*,b.name as itemname,c.name as millname " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
        "order by c.name,a.issuedocno")
    sVar_20 = &H50F680
    Call GetPrintSetup()
    mRsTemp = &H50F680
    Do
        mField_44 = Format(mRs!issuedocno, "######0")
        Call Proc_00705520()
        mField_44 = vVar_20
        Call Proc_00705520()
        mField_44 = vVar_20
        Call Proc_00705520()
        mField_44 = Format(mRs!ChlnDate, "dd/mm/yy")
        Call Proc_00705520()
        mField_44 = vVar_1c4
        Call Proc_00705520()
        mField_44 = mRs!ItemName
        sVar_20 = "####0"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_44 = vVar_1c4
        sVar_20 = "#######0.000"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_44 = vVar_1c4
        If 87 <> 1 Then
            Do
                If mRs!issuedocno = mRs!issuedocno Then
                    mField_44 = ""
                    sVar_20 = "####0"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_44 = vVar_1c4
                    sVar_20 = "#######0.000"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_44 = vVar_1c4
                    mRs.MoveNext
                End If
            Loop
        End If
        If mRs.EOF <> 1 Then
            mRs.MoveNext
        End If
    Loop
    If mRs.EOF <> 1 Then
        mRsCheck = "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & _
            "from issuemst a, item b, accmst c,issuedet d " & _
            "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_320.Text, "yyyymmdd") & _
            "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
            "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & _
            "order by b.name,a.issuedocno,d.srno"
    Else
        mRsCheck = "select a.*,b.name as itemname,c.name as millname " & _
            "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
            Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & _
            "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
            "order by b.name,a.issuedocno"
    End If
    Call OpenRecordset(mRs, "select a.*,b.name as itemname,c.name as millname " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_320.Value, "yyyymmdd") & "' and '" & Format(ctl_31c.Text, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
        "order by b.name,a.issuedocno")
    sVar_20 = &H50F680
    Call GetPrintSetup()
    mRsTemp = &H50F680
    Do
        If Not mRs.EOF Then
            mField_44 = Format(mRs!issuedocno, "######0")
            Call Proc_00705520()
            mField_44 = vVar_20
            Call Proc_00705520()
            mField_44 = vVar_20
            Call Proc_00705520()
            mField_44 = Format(mRs!ChlnDate, "dd/mm/yy")
            Call Proc_00705520()
            mField_44 = vVar_1c4
            Call Proc_00705520()
            mField_44 = mRs!millname
            sVar_20 = "####0"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_44 = vVar_1c4
            sVar_20 = "#######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_44 = vVar_1c4
            If 87 <> 1 Then
                Do
                    If mRs!issuedocno = mRs!issuedocno Then
                        mField_44 = ""
                        sVar_20 = "####0"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_44 = vVar_1c4
                        sVar_20 = "#######0.000"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mField_44 = vVar_1c4
                        mRs.MoveNext
                    End If
                Loop
            End If
        End If
        If mRs.EOF <> 1 Then
            mRs.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_00b23f00()
    Dim vVar_114 As Variant
    mField_4a = gCompAdr1 & "'" & gCompAdr2
    mField_44 = gCompAdr3 & "'" & gCompCity
    Call Proc_00705520()
    mField_44 = vVar_114
    mField_44 = "Mill Issue Register From " & Format(ctl_320.Text, "dd/mm/yyyy") & " To " & _
        Format(ctl_31c.Text, "dd/mm/yyyy")
    Call Proc_00705520()
    mField_44 = mField_44
End Sub
