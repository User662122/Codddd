VERSION 5.00
Begin VB.Form frmRojMal
   Caption         =   "frmRojMal"
End
Attribute VB_Name = "frmRojMal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRojMal (Forms/Reports_Ledger_FinalAccounts/frmRojMal.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5a As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_1066440(ByRef pArg1 As Variant)
    If pArg1 = 3 Then
    Else
        gCon.Execute "delete from ldr1"
        mSql = "select * from ldr1 order by acc_code"
        Call OpenRecordset(mRsAux, "select * from ldr1 order by acc_code")
        If Not (mField_44.RecordCount) Then
            If 0 > mField_44!no_1 Then
                mRsAux.AddNew
                mRsAux!acc_code = Left(mField_44!Series, 1) & Format(mField_44!no_1, "000000000")
                mRsAux.Update
            End If
        End If
        If Not (mField_44.RecordCount) Then
            MsgBox "Cash On Hand A/c Not Define", 64, "Message"
        Else
            Call Proc_00999cc0()
        End If
    End If
End Sub

Private Sub QueryData_1067050()
    Call Proc_00703b80()
    mSql = "select * from control " & "where prog_name = 'CASHONHAND'"
    Call OpenRecordset(mField_44, "select * from control " & "where prog_name = 'CASHONHAND'")
    If Not (mField_44.RecordCount) Then
        MsgBox "Please Define CASH ON HANE A/c In System Setup", 64, "Message"
    End If
    mSql = "select * from ldr1 order by acc_code"
    Call OpenRecordset(mRsAux, "select * from ldr1 order by acc_code")
    mSql = "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "  and (sys_flag <> 'Y' or acc_code = 'A100000001') " & "order by name")
End Sub

Private Sub QueryData_10673a0()
    Dim rs_30 As ADODB.Recordset
    Dim sVar_44 As String
    Dim sVar_4c As String
    Dim sVar_50 As String
    Dim vVar_44 As Variant
    Dim vVar_48 As Variant
    Dim vVar_4c As Variant
    mSql = "select * from ldr1"
    Call OpenRecordset(mRsCheck, "select * from ldr1")
    mSql = "select a.* " & "from accmst a, ldr1 b " & "where a.acc_code = b.acc_code "
    Call OpenRecordset(mRs, "select a.* " & "from accmst a, ldr1 b " & "where a.acc_code = b.acc_code ")
    Call Proc_00707580()
    mSql = "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
        "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & _
        Format(0, "yyyymmdd") & "' " & "group by a.acc_code"
    Call OpenRecordset(mField_48, "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
        "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & _
        Format(0, "yyyymmdd") & "' " & "group by a.acc_code")
    mSql = "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & "       e.name as name2 " & _
        "from eff b, inf c, accmst e " & "where b.acc_code = e.acc_code " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.dbcr = 'C' " & "  and c.tran_type = b.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' "
    mSql = "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & "       e.name as name2 " & _
        "from eff b, inf c, accmst e " & "where b.acc_code = e.acc_code " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.dbcr = 'C' " & "  and c.tran_type = b.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(b.vchdate,'yyyymmdd'),b.vchno"
    Call OpenRecordset(mRsAux, "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & "       e.name as name2 " & _
        "from eff b, inf c, accmst e " & "where b.acc_code = e.acc_code " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.dbcr = 'C' " & "  and c.tran_type = b.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(b.vchdate,'yyyymmdd'),b.vchno")
    mSql = "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & _
        "       e.name as name2,f.ldr_seq " & "from eff b, inf c, accmst e, ldr_seq f " & _
        "where b.acc_code = e.acc_code " & "  and c.bt = f.bt " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.dbcr = 'D' " & "  and c.tran_type = b.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' "
    mSql = "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & _
        "       e.name as name2,f.ldr_seq " & "from eff b, inf c, accmst e, ldr_seq f " & _
        "where b.acc_code = e.acc_code " & "  and c.bt = f.bt " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.dbcr = 'D' " & "  and c.tran_type = b.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.vchno"
    Call OpenRecordset(mRsTemp, "select b.acc_code,b.bt,b.vchno,b.vchdate,b.acc_code2,b.tran_amt,b.dbcr,b.naration,b.tran_type, " & _
        "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & _
        "       e.name as name2,f.ldr_seq " & "from eff b, inf c, accmst e, ldr_seq f " & _
        "where b.acc_code = e.acc_code " & "  and c.bt = f.bt " & "  and c.bt = b.bt " & _
        "  and c.vchno = b.vchno " & "  and b.dbcr = 'D' " & "  and c.tran_type = b.tran_type " & _
        "  and format(b.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.vchno")
    mSql = "select * from pth " & "where (bt = 'SL' or bt = 'PU') " & "  and paymode = 'CH' "
    Call OpenRecordset(rs_30, "select * from pth " & "where (bt = 'SL' or bt = 'PU') " & "  and paymode = 'CH' ")
    sVar_44 = 0x549a04
    Call GetPrintSetup()
    mField_54 = 0x549a04
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    sVar_44 = vVar_4c
    Call Proc_00705fd0()
    Do
        If 1 <= 0 Then
            Do
                If "PU" = "yyyymmdd" Then
                    mSql = "bt = '" & ctl_308.Text & "' " & "  and id_no = '" & _
                        ("SL" = ctl_308.Text Or "PU" = "yyyymmdd") & "'"
                Else
                End If
            Loop
        End If
    Loop
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    If mRsAux <= 1 Then
        Do
            If "PU" = "Acc_code = '" & ctl_308.Text & "'" Then
                mSql = "bt = '" & ctl_308.Text & "' " & "  and id_no = '" & _
                    ("SL" = ctl_308.Text Or "PU" = "Acc_code = '" & ctl_308.Text & "'") & "'"
            Else
            End If
        Loop
        sVar_44 = "########0.00"
        Call Proc_00705fd0()
    End If
    mField_5a = mRsTemp
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    sVar_4c = "########0.00"
    Call Proc_00705fd0()
    sVar_50 = vVar_44
    Call Proc_00705fd0()
    sVar_4c = "########0.00"
    Call Proc_00705fd0()
    sVar_44 = "########0.00"
    Call Proc_00705fd0()
    sVar_4c = vVar_48
    Call Proc_00705fd0()
End Sub

Private Sub Proc_0106a530()
    mField_5a = gCompAdr1 & "'" & gCompAdr2
End Sub

Private Sub QueryData_106abc0()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_5c As String
    Dim sVar_64 As String
    Dim vVar_184 As Variant
    Dim vVar_64 As Variant
    mSql = "select * from ldr1"
    Call OpenRecordset(mRsCheck, "select * from ldr1")
    mSql = "select a.* " & "from accmst a, ldr1 b " & "where a.acc_code = b.acc_code "
    Call OpenRecordset(0, "select a.* " & "from accmst a, ldr1 b " & "where a.acc_code = b.acc_code ")
    Call Proc_00707580()
    mSql = "select * from pth " & "where (bt = 'SL' or bt = 'PU') " & "  and paymode = 'CH' " & _
        "  and format(vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' "
    Call OpenRecordset(rs_3c, "select * from pth " & "where (bt = 'SL' or bt = 'PU') " & _
        "  and paymode = 'CH' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' ")
    sVar_5c = 0x549a04
    Call GetPrintSetup()
    mField_54 = 0x549a04
    mSql = "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
        "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & _
        Format(0, "yyyymmdd") & "' " & "group by a.acc_code"
    Call OpenRecordset(mField_48, "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
        "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & _
        Format(0, "yyyymmdd") & "' " & "group by a.acc_code")
    Do
        mSql = "select b.vchdate,b.bt,b.tran_type,b.vchno,b.dbcr,b.acc_code,b.acc_code2,b.tran_amt,b.naration, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & _
            "       e.name as name2,iif(b.dbcr = 'D','1','2') as dbcrsr,b.line_no,F.LDR_SEQ " & _
            "from eff b, inf c, accmst e, ldr_seq f " & "where b.acc_code = e.acc_code " & _
            "  and c.bt = f.bt " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
            "  and c.tran_type = b.tran_type " & "  and format(b.vchdate,'yyyymmdd') = '" & _
            Format(Me, "yyyymmdd") & "' "
        mSql = "select b.vchdate,b.bt,b.tran_type,b.vchno,b.dbcr,b.acc_code,b.acc_code2,b.tran_amt,b.naration, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & _
            "       e.name as name2,iif(b.dbcr = 'D','1','2') as dbcrsr,b.line_no,F.LDR_SEQ " & _
            "from eff b, inf c, accmst e, ldr_seq f " & "where b.acc_code = e.acc_code " & _
            "  and c.bt = f.bt " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
            "  and c.tran_type = b.tran_type " & "  and format(b.vchdate,'yyyymmdd') = '" & _
            Format(Me, "yyyymmdd") & "' " & _
            "order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.bt,b.tran_type,b.vchno,b.dbcr"
        Call OpenRecordset(mRsAux, "select b.vchdate,b.bt,b.tran_type,b.vchno,b.dbcr,b.acc_code,b.acc_code2,b.tran_amt,b.naration, " & _
            "       c.refno,c.refdate,(c.naration) as INFNAR,b.line_no,c.id_no, " & _
            "       e.name as name2,iif(b.dbcr = 'D','1','2') as dbcrsr,b.line_no,F.LDR_SEQ " & _
            "from eff b, inf c, accmst e, ldr_seq f " & "where b.acc_code = e.acc_code " & _
            "  and c.bt = f.bt " & "  and c.bt = b.bt " & "  and c.vchno = b.vchno " & _
            "  and c.tran_type = b.tran_type " & "  and format(b.vchdate,'yyyymmdd') = '" & _
            Format(Me, "yyyymmdd") & "' " & _
            "order by format(b.vchdate,'yyyymmdd'),f.ldr_seq,b.bt,b.tran_type,b.vchno,b.dbcr")
        sVar_5c = "########0.00"
        Call Proc_00705fd0()
        sVar_5c = vVar_64
        Call Proc_00705fd0()
        Do
            Do
                If "PU" = Format(Me, "yyyymmdd") & "yyyymmdd" Then
                    mSql = "bt = '" & "yyyymmdd" & "' " & "  and id_no = '" & _
                        ("SL" = "yyyymmdd" Or "PU" = Format(Me, "yyyymmdd") & "yyyymmdd") & "'"
                End If
                mField_68 = ""
                mField_6c = ""
                If "PA" = "bt = '" & "yyyymmdd" & "' " Then
                    mSql = "select * from effline " & "where bt = '" & "yyyymmdd" & "' " & "  and vchno = '" & _
                        "bt = '" & "yyyymmdd" & "' " & "  and id_no = '" & _
                        ("SL" = "yyyymmdd" Or "PU" = Format(Me, "yyyymmdd") & "yyyymmdd") & "' " & _
                        "  and tran_type = '" & _
                        "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
                        "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
                        "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & _
                        "' and '" & Format(0, "yyyymmdd") & "' " & "' " & "  and line_no = " & _
                        IIf(0 = vVar_184, 1, 0)
                    Call OpenRecordset(mField_4c, "select * from effline " & "where bt = '" & "yyyymmdd" & _
                        "' " & "  and vchno = '" & "bt = '" & "yyyymmdd" & "' " & "  and id_no = '" & _
                        ("SL" = "yyyymmdd" Or "PU" = Format(Me, "yyyymmdd") & "yyyymmdd") & "' " & _
                        "  and tran_type = '" & _
                        "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
                        "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
                        "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & _
                        "' and '" & Format(0, "yyyymmdd") & "' " & "' " & "  and line_no = " & _
                        IIf(0 = vVar_184, 1, 0))
                    If Not (mField_48.RecordCount) Then
                        mField_6c = "yyyymmdd"
                        If "RE" = "yyyymmdd" Then
                            mField_68 = "yyyymmdd"
                        Else
                        End If
                        If Trim(mField_48!dbamt) = Trim("yyyymmdd") Then
                            mField_68 = ""
                        End If
                    End If
                End If
                If "D" = Trim("yyyymmdd") Then
                    sVar_5c = "########0.00"
                    Call Proc_00705fd0()
                Else
                    sVar_5c = "########0.00"
                    Call Proc_00705fd0()
                End If
            Loop
            mField_5a = 40
        Loop
        sVar_5c = "########0.00"
        Call Proc_00705fd0()
        sVar_64 = "########0.00"
        Call Proc_00705fd0()
        Me = "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
            "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & _
            Format(mField_60, "yyyymmdd") & "' " & "group by a.acc_code"
        Call OpenRecordset(mField_48, "select a.acc_code,sum(iif(dbcr = 'C',tran_amt,0)) as CRAMT, sum(iif(dbcr = 'D',tran_amt,0)) as DBAMT " & _
            "from eff a, ldr1 b " & "where a.acc_code = b.acc_code " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & _
            Format(mField_60, "yyyymmdd") & "' " & "group by a.acc_code")
        sVar_5c = "########0.00"
        Call Proc_00705fd0()
        sVar_5c = vVar_64
        Call Proc_00705fd0()
    Loop
End Sub

Private Sub Proc_0106f760()
    mField_5a = gCompAdr1 & "'" & gCompAdr2
End Sub
