VERSION 5.00
Begin VB.Form frmSalPurRegTax
   Caption         =   "frmSalPurRegTax"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin MSComctlLib.ProgressBar prg_30c
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_32c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_358
   End
End
Attribute VB_Name = "frmSalPurRegTax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSalPurRegTax (Forms/Reports_Registers_Stock_Tax/frmSalPurRegTax.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 22)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_11c As Variant
Private mField_120 As Variant
Private mField_20c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_66 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c0 As Variant
Private mField_c4 As Variant
Private mField_c8 As Variant
Private mField_cc As Variant
Private mField_d0 As Variant
Private mField_d4 As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e2 As Variant
Private mField_e4 As Variant
Private mField_ec As Variant
Private mField_f0 As Variant
Private mField_f2 As Variant
Private mField_f4 As Variant
Private mField_f8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_e9db30()
    Dim sVar_34 As String
    Dim sVar_38 As String
    Dim sVar_40 As String
    Dim vVar_1d8 As Variant
    Dim vVar_20 As Variant
    Dim vVar_38 As Variant
    Dim vVar_48 As Variant
    Dim vVar_f4 As Variant
    mField_ec = "SL"
    mField_ec = "PU"
    mField_ec = "CN"
    mField_ec = "DN"
    mField_74 = ""
    Do
        If gVar_1893458 <= gVar_1893458 Then
            If ctl_344.Value <> "Y" Then
                mField_74 = ctl_344.Value & ", "
            End If
            mField_66 = 1
        End If
    Loop
    mField_74 = Trim(ctl_344.Value & ", ")
    If Len(Trim(ctl_344.Value & ", ")) > 1 Then
        mField_74 = Left(Trim(ctl_344.Value & ", "), Len(Trim(ctl_344.Value & ", ")))
    End If
    mField_68 = ""
    Do
        If 2 <= 2 Then
            If ctl_348.Value <> "Y" Then
                mField_68 = "'" & ctl_348.Value & "'"
                vVar_20 = ctl_348.Value
            End If
            mField_66 = 1
        End If
    Loop
    mField_68 = Trim("'" & ctl_348.Value & "'")
    If Len(Trim("'" & ctl_348.Value & "'")) > 2 Then
        mField_68 = Left(Trim("'" & ctl_348.Value & "'"), Len(Trim("'" & ctl_348.Value & "'")))
    End If
    mField_6c = ""
    mField_f8 = ""
    mField_66 = 1
    Do
        If ctl_34c.Value <> "Y" Then
            mField_6c = "'" & Format(ctl_34c.Value, "O") & "'"
            mField_f8 = ctl_34c.Value
        End If
        mField_66 = 1
    Loop
    mField_6c = Trim("'" & Format(ctl_34c.Value, "O") & "'")
    If Len(Trim("'" & Format(ctl_34c.Value, "O") & "'")) > 2 Then
        mField_6c = Left(Trim("'" & Format(ctl_34c.Value, "O") & "'"), Len(Trim("'" & _
            Format(ctl_34c.Value, "O") & "'")))
    End If
    MsgBox "Under Devlopment", 0
    CrystalReport_358.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_358.Value = gConStr
    CrystalReport_358.UserName = "admin"
    CrystalReport_358.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_358.ReportFileName = App.Path & "\Reports\SalPurRegTax.rpt"
    CrystalReport_358.ReportFileName = App.Path & "\Reports\ColRegParty.rpt"
    sVar_34 = "Party Wise "
    CrystalReport_358.Value = "CompName =  '" & gCompName & "'"
    CrystalReport_358.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_358.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_358.Value = "gbill =  " & CStr(mField_7c)
    CrystalReport_358.Value = "gcst =  " & CStr(mField_84)
    CrystalReport_358.Value = "gf1 =  " & CStr(mField_8c)
    CrystalReport_358.Value = "gf2 =  " & CStr(mField_94)
    CrystalReport_358.Value = "mfdt = '" & Format(ctl_354.Text, "dd/mm/yyyy") & "'"
    CrystalReport_358.Value = "mtdt = '" & Format(ctl_350.Text, "dd/mm/yyyy") & "'"
    CrystalReport_358.Value = "mr1 = '" & "(List of " & gDefaultTranType & 0x53ff60
    CrystalReport_358.Value = "mr2 = '" & "List of " & gDefaultTranType & "of goods in state'"
    CrystalReport_358.Value = "mgtrantype = '" & gDefaultTranType & "'"
    CrystalReport_358.Value = vVar_f4
    mField_e2 = 14
    If "" <> Trim(Left(Trim(ctl_344.Value & ", "), Len(Trim(ctl_344.Value & ", ")))) Then
        mField_64 = 3
        Do
            If 3 <= vVar_1d8 Then
                mField_e0 = mField_4c
                mField_60 = 0x540044 & Trim(Format(mField_4c, 0x51b0d4)) & " = 'GVAT'"
                CrystalReport_358.Value = 0x540044 & Trim(Format(mField_4c, 0x51b0d4)) & " = 'GVAT'"
                Do
                    If ctl_348.Value = 0x540044 & Trim(Format(mField_4c, 0x51b0d4)) & " = 'GVAT'" Then
                        mField_66 = 1
                    End If
                Loop
            End If
            mField_e2 = 1
            mField_60 = 0x540044 & Trim(Format(mField_4c, 0x51b0d4)) & Trim(Format(mField_4c, 0x51b0d4)) & _
                " = '" & ctl_348.Value & "'"
        Loop
    End If
    mField_64 = 10
    Do
        If 10 <= mRsCheck Then
            mField_e2 = mRsCheck
            mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & 0x540044 & _
                Trim(Format(mField_4c, 0x51b0d4)) & Trim(Format(mField_4c, 0x51b0d4)) & " = '" & _
                ctl_348.Value & "'" & "'"
            CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & 0x540044 & _
                Trim(Format(mField_4c, 0x51b0d4)) & Trim(Format(mField_4c, 0x51b0d4)) & " = '" & _
                ctl_348.Value & "'" & "'"
            Do
                If mRsCheck.Fields(0) <= mRsCheck.Fields(0) Then
                    If ctl_348.Value = 0 Then
                        mField_66 = 1
                    End If
                End If
            Loop
        End If
        mField_e2 = 1
        mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & _
            ctl_348.Value & "'"
        CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & _
            Trim(Format(vVar_48, 0x51b0d4)) & " = '" & ctl_348.Value & "'"
        mField_64 = mField_60
    Loop
    mField_e0 = 1
    mField_e2 = CrystalReport_358
    mField_60 = 0x540044 & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_358.Value = 0x540044 & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    mField_e2 = mField_60
    mField_60 = 0x540044 & Trim(Format(1, 0x51b0d4)) & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_358.Value = 0x540044 & Trim(Format(1, 0x51b0d4)) & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    mField_e2 = mField_60
    CrystalReport_358.Value = "mcst = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_358.Value = "mitemdisp = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_358.Value = "mcstdisp = 0"
    mField_e2 = "mcstdisp = 0"
    If "" <> Trim(Left(Trim(ctl_344.Value & ", "), Len(Trim(ctl_344.Value & ", ")))) Then
        CrystalReport_358.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Do
            CrystalReport_358.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Loop
        CrystalReport_358.Value = "d0 = 1"
    End If
    sVar_40 = 0x5400c8
    Call Proc_007171b0()
    CrystalReport_358.Action = 1
    CrystalReport_358.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_358.Value = gConStr
    CrystalReport_358.UserName = "admin"
    CrystalReport_358.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_358.ReportFileName = App.Path & "\Reports\SalPurRegTaxSUM.rpt"
    CrystalReport_358.ReportFileName = App.Path & "\Reports\ColRegParty.rpt"
    sVar_34 = "Party Wise "
    CrystalReport_358.Value = "CompName =  '" & gCompName & "'"
    CrystalReport_358.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_358.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_358.Value = "gbill =  " & CStr(mField_7c)
    CrystalReport_358.Value = "gcst =  " & CStr(mField_84)
    CrystalReport_358.Value = "gf1 =  " & CStr(mField_8c)
    CrystalReport_358.Value = "gf2 =  " & CStr(mField_94)
    CrystalReport_358.Value = "mfdt = '" & Format(ctl_354.Text, "dd/mm/yyyy") & "'"
    CrystalReport_358.Value = "mtdt = '" & Format(ctl_350.Text, "dd/mm/yyyy") & "'"
    CrystalReport_358.Value = "mr1 = '" & "(List of " & gDefaultTranType & 0x53ff60
    CrystalReport_358.Value = "mr2 = '" & "List of " & gDefaultTranType & "of goods in state'"
    CrystalReport_358.Value = "mgtrantype = '" & gDefaultTranType & "'"
    CrystalReport_358.Value = vVar_f4
    mField_e2 = 14
    If "" <> Trim(Left(Trim(ctl_344.Value & ", "), Len(Trim(ctl_344.Value & ", ")))) Then
        mField_64 = 3
        Do
            If 3 <= mField_4c Then
                mField_e2 = mField_4c
                mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = 'GVAT'"
                CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = 'GVAT'"
                Do
                    If ctl_348.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = 'GVAT'" Then
                        mField_66 = 1
                    End If
                Loop
            End If
            mField_e2 = 1
            mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & _
                " = '" & ctl_348.Value & "'"
        Loop
    End If
    mField_64 = 10
    Do
        If 10 <= mRsCheck Then
            mField_e2 = mRsCheck
            mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & 0x540044 & _
                Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & ctl_348.Value & _
                "'" & "'"
            CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & 0x540044 & _
                Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & ctl_348.Value & _
                "'" & "'"
            Do
                If mRsCheck.Fields(0) <= mRsCheck.Fields(0) Then
                    If ctl_348.Value = 0 Then
                        mField_66 = 1
                    End If
                End If
            Loop
        End If
        mField_e2 = 1
        mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & _
            ctl_348.Value & "'"
        CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & _
            Trim(Format(vVar_48, 0x51b0d4)) & " = '" & ctl_348.Value & "'"
        mField_64 = mField_60
    Loop
    mField_e0 = 1
    mField_e2 = CrystalReport_358
    mField_60 = 0x540044 & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_358.Value = 0x540044 & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    mField_e2 = mField_60
    mField_60 = 0x540044 & Trim(Format(1, 0x51b0d4)) & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_358.Value = 0x540044 & Trim(Format(1, 0x51b0d4)) & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    mField_e2 = mField_60
    CrystalReport_358.Value = "mcst = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_358.Value = "mitemdisp = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_358.Value = "mcstdisp = 0"
    mField_e2 = "mcstdisp = 0"
    If "" <> Trim(Left(Trim(ctl_344.Value & ", "), Len(Trim(ctl_344.Value & ", ")))) Then
        CrystalReport_358.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Do
            CrystalReport_358.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Loop
        CrystalReport_358.Value = "d0 = 1"
    End If
    sVar_40 = 0x5400c8
    Call Proc_007171b0()
    CrystalReport_358.Action = 1
    CrystalReport_358.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_358.Value = gConStr
    CrystalReport_358.UserName = "admin"
    CrystalReport_358.Password = gDataPath & "Accurate.mdb" & gDbPassword
    CrystalReport_358.ReportFileName = App.Path & "\Reports\SalPurRegTaxSUM1.rpt"
    CrystalReport_358.ReportFileName = App.Path & "\Reports\ColRegParty.rpt"
    sVar_34 = "Party Wise "
    CrystalReport_358.Value = "CompName =  '" & gCompName & "'"
    CrystalReport_358.Value = "CompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_358.Value = "CompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport_358.Value = "gbill =  " & CStr(mField_7c)
    CrystalReport_358.Value = "gcst =  " & CStr(mField_84)
    CrystalReport_358.Value = "gf1 =  " & CStr(mField_8c)
    CrystalReport_358.Value = "gf2 =  " & CStr(mField_94)
    CrystalReport_358.Value = "mfdt = '" & Format(ctl_354.Text, "dd/mm/yyyy") & "'"
    CrystalReport_358.Value = "mtdt = '" & Format(ctl_350.Text, "dd/mm/yyyy") & "'"
    CrystalReport_358.Value = "mr1 = '" & "(List of " & gDefaultTranType & 0x53ff60
    CrystalReport_358.Value = "mr2 = '" & "List of " & gDefaultTranType & "of goods in state'"
    CrystalReport_358.Value = "mgtrantype = '" & gDefaultTranType & "'"
    CrystalReport_358.Value = vVar_f4
    mField_e2 = 14
    If "" <> Trim(Left(Trim(ctl_344.Value & ", "), Len(Trim(ctl_344.Value & ", ")))) Then
        mField_64 = 3
        Do
            If 3 <= mField_4c Then
                mField_e2 = mField_4c
                mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = 'GVAT'"
                CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = 'GVAT'"
                Do
                    If ctl_348.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = 'GVAT'" Then
                        mField_66 = 1
                    End If
                Loop
            End If
            mField_e2 = 1
            mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & _
                " = '" & ctl_348.Value & "'"
        Loop
    End If
    mField_64 = 10
    Do
        If 10 <= mRsCheck Then
            mField_e2 = mRsCheck
            mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & 0x540044 & _
                Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & ctl_348.Value & _
                "'" & "'"
            CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & 0x540044 & _
                Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & ctl_348.Value & _
                "'" & "'"
            Do
                If mRsCheck.Fields(0) <= mRsCheck.Fields(0) Then
                    If ctl_348.Value = 0 Then
                        mField_66 = 1
                    End If
                End If
            Loop
        End If
        mField_e2 = 1
        mField_60 = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & Trim(Format(vVar_48, 0x51b0d4)) & " = '" & _
            ctl_348.Value & "'"
        CrystalReport_358.Value = 0x540044 & Trim(Format(vVar_48, 0x51b0d4)) & _
            Trim(Format(vVar_48, 0x51b0d4)) & " = '" & ctl_348.Value & "'"
        mField_64 = mField_60
    Loop
    mField_e0 = 1
    mField_e2 = CrystalReport_358
    mField_60 = 0x540044 & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_358.Value = 0x540044 & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    mField_e2 = mField_60
    mField_60 = 0x540044 & Trim(Format(1, 0x51b0d4)) & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    CrystalReport_358.Value = 0x540044 & Trim(Format(1, 0x51b0d4)) & Trim(Format(1, 0x51b0d4)) & " = 'OTHER'"
    mField_e2 = mField_60
    CrystalReport_358.Value = "mcst = '" & IIf(0, "Y", "N") & "'"
    CrystalReport_358.Value = "mitemdisp = '" & IIf(0, "Y", "N") & "'"
    If "" <> Trim(Left(Trim(ctl_344.Value & ", "), Len(Trim(ctl_344.Value & ", ")))) Then
        CrystalReport_358.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Do
            CrystalReport_358.Value = "d0 = " & CStr(mRsCheck.RecordCount)
        Loop
        CrystalReport_358.Value = "d0 = 1"
    End If
    sVar_40 = 0x5400c8
    Call Proc_007171b0()
    CrystalReport_358.Action = 1
    If "DN" = "PU" Then
    Else
        If "DN" = "SL" Then
        Else
            If "DN" = "CN" Then
                mField_11c = "Purchase Return"
            Else
                mField_11c = "Sales Return"
            End If
        End If
    End If
    mField_120 = "from"
    sVar_38 = 0x540194
    Call GetPrintSetup()
    mField_e4 = vVar_38
    sVar_38 = 0x540194
    Call GetPrintSetup()
    mField_e4 = vVar_38
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_ea82f0()
    Call Proc_00703b80()
    mField_60 = "select * from inf where bt = 'PU'"
    Call OpenRecordset(mField_48, "select * from inf where bt = 'PU'")
    Do
        If Not mField_48.EOF Then
            mField_60 = "update pth set acc_code = '" & mField_48!acc_code & "' " & "where bt = '" & _
                mField_48!bt & "' " & "  and vchno = '" & mField_48!VchNo & "' " & "  and tran_type = '" & _
                mField_48!tran_type & "'"
            gCon.Execute "update pth set acc_code = '" & mField_48!acc_code & "' " & "where bt = '" & _
                mField_48!bt & "' " & "  and vchno = '" & mField_48!VchNo & "' " & "  and tran_type = '" & _
                mField_48!tran_type & "'"
            mField_48.MoveNext
        End If
    Loop
    mField_60 = "select * from addr "
    Call OpenRecordset(mField_48, "select * from addr ")
    mField_60 = "select * from addons order by name"
    Call OpenRecordset(mField_54, "select * from addons order by name")
    ctl_344.WindowTitle = 0
    ctl_344.Value = 0
    ctl_344.Value = 3000
    ctl_344.Value = 0
    Do
        If Not mField_54.EOF Then
            ctl_344.WindowTitle = ctl_344.WindowTitle
            ctl_344.Value = mField_54!addons
            ctl_344.Value = mField_54!Name
            mField_54.MoveNext
        End If
    Loop
    mField_60 = "select * from taxcode order by name"
    Call OpenRecordset(mRsAux, "select * from taxcode order by name")
    ctl_348.WindowTitle = 0
    ctl_348.Value = 800
    ctl_348.Value = 2600
    ctl_348.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_348.WindowTitle = ctl_348.WindowTitle
            ctl_348.Value = mRsAux!taxcode
            ctl_348.Value = mRsAux!Name
            mRsAux.MoveNext
        End If
    Loop
End Sub

Private Sub QueryData_eace00()
    Dim rs_24 As ADODB.Recordset
    If gDefaultTranType = "Purchase" Then
        mField_ec = "PU"
    Else
        If gDefaultTranType = "Sales" Then
            mField_ec = "SL"
        Else
            If gDefaultTranType = "Journal Voucher" Then
                mField_ec = "JV"
            Else
                If gDefaultTranType = "Debit Note" Then
                    mField_ec = "CN"
                Else
                    If gDefaultTranType = "Credit Note" Then
                        mField_ec = "DN"
                    Else
                    End If
                End If
            End If
        End If
    End If
    If gDefaultTranType = "CashBank" Then
        mField_60 = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mField_44, "Select * from accmst " & _
            "where acc_code not in (select parent_code from accbom) " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_34c.WindowTitle = 1
        ctl_34c.Value = "ALL CASH / BANK"
        Do
            If Not mField_44.EOF Then
                ctl_34c.WindowTitle = ctl_34c.WindowTitle
                ctl_34c.Value = mField_44!Name
                ctl_34c.Value = 0x4f66c0
                mField_44.MoveNext
            End If
        Loop
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_60 = "Select * from trantype order by bt,name"
    Else
        If gDefaultTranType = "Purchase" Then
            If gDefaultTranType = "Purchase" Then
                mField_60 = "Select * from trantype " & "where bt = 'PU' or bt = 'CN' " & "order by bt,name"
            Else
                mField_60 = ctl_34c & "where bt = 'SL' or bt = 'DN' " & "order by bt,name"
                mField_60 = "Select * from trantype " & "where bt = '" & "DN" & "' " & "order by bt,name"
            End If
        End If
    End If
    mField_60 = "Select * from trantype " & "where bt = '" & "DN" & "' " & "order by bt,name"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from trantype " & "where bt = '" & "DN" & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_34c.WindowTitle = 1
    ctl_34c.Value = "ALL BOOK"
    ctl_34c.WindowTitle = 1
    mField_78 = ""
    mField_64 = 1
    Do
        ctl_34c.WindowTitle = ctl_34c.WindowTitle
        ctl_34c.Value = rs_24!bt
        If "SL" = rs_24!bt Then
            ctl_34c.Value = "SALES"
        End If
        If "PU" = rs_24!bt Then
            ctl_34c.Value = "PURCHASE"
        End If
        If "RE" = rs_24!bt Then
            ctl_34c.Value = "RECEIPT"
        End If
        If "PA" = rs_24!bt Then
            ctl_34c.Value = "PAYMENT"
        End If
        If "JV" = rs_24!bt Then
            ctl_34c.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_24!bt Then
            ctl_34c.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_24!bt Then
            ctl_34c.Value = "DEBIT NOTE"
        End If
        If 0x4f66c0 = rs_24!bt Then
            ctl_34c.Value = "CASH/BANK"
        End If
        mField_78 = rs_24!bt
        ctl_34c.WindowTitle = ctl_34c.WindowTitle
        ctl_34c.Value = rs_24!bt
        ctl_34c.Value = ("     " + rs_24!Name)
        ctl_34c.Value = rs_24!tran_type
        ctl_34c.WindowTitle = ctl_34c.Value
        ctl_34c.Value = rs_24!bt
        ctl_34c.Value = ("     " + rs_24!Name)
        ctl_34c.Value = rs_24!tran_type
        ctl_34c.Value = rs_24!ShortName
        rs_24.MoveNext
        mField_64 = rs_24
    Loop
    ctl_34c.Value = 0
    ctl_34c.Value = 3400
    ctl_34c.Value = 0
End Sub

Private Sub QueryData_eaff50()
    mField_60 = "Select * from accmst " & _
        "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name"
    Call OpenRecordset(mField_44, "Select * from accmst " & _
        "where  (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
        "  and sys_flag <> 'Y' " & "  and grp_flag <> 'Y' " & "order by name")
    ctl_340.WindowTitle = 0
    ctl_340.Value = 0
    ctl_340.Value = 3200
    ctl_340.Value = 0
    Do
        If Not mField_44.EOF Then
            ctl_340.WindowTitle = ctl_340.WindowTitle
            ctl_340.Value = mField_44!acc_code
            ctl_340.Value = mField_44!Name
            ctl_340.Value = ""
            mField_44.MoveNext
        End If
    Loop
End Sub

Private Sub QueryData_eb06b0()
    Dim rs_74 As ADODB.Recordset
    Dim vVar_98 As Variant
    mField_60 = "select * from addons " & "where fieldname = 'ADDTAX' or fieldname = 'ADDVAT' "
    Set rs_74 = New ADODB.Recordset
    mField_60 = "select * from addons " & "where name = 'EXCISE DUTY' or fieldname = 'EXC' " & _
        "   or name = 'EDU CESS' or fieldname = 'EDU' "
    Set rs_74 = New ADODB.Recordset
    mField_60 = "select * from addons " & "where name = 'GVAT' or fieldname = 'GVAT' "
    Set rs_74 = New ADODB.Recordset
    mField_74 = ""
    Do
        mField_74 = Left(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & _
            ", "), Len(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ", "))) & ", "
    Loop
    mField_74 = Trim(Left(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & _
        ", "), Len(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ", "))) & ", ")
    If Len(Trim(Left(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ", "), Len(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ", "))) & ", ")) > 1 Then
        mField_74 = Left(Trim(Left(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & _
            ", "), Len(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ", "))) & _
            ", "), Len(Trim(Left(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & _
            ", "), Len(Trim(Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ", "))) & ", ")))
    End If
    mField_6c = ""
    mField_70 = ""
    mField_66 = 1
    Do
        If rs_74 <= rs_74 Then
            If ctl_34c.Value <> "Y" Then
                mField_6c = "'" & Format(ctl_34c.Value, "O") & "'"
                mField_70 = "(PTH.bt = '" & ctl_34c.Value & "' and PTH.tran_type = '" & _
                    Format(ctl_34c.Value, "O") & "') or "
            End If
        End If
    Loop
    mField_6c = Trim("'" & Format(ctl_34c.Value, "O") & "'")
    mField_70 = Trim("(PTH.bt = '" & ctl_34c.Value & "' and PTH.tran_type = '" & Format(ctl_34c.Value, "O") & _
        "') or ")
    If Len(Trim("'" & Format(ctl_34c.Value, "O") & "'")) > 2 Then
        mField_6c = Left(Trim("'" & Format(ctl_34c.Value, "O") & "'"), Len(Trim("'" & _
            Format(ctl_34c.Value, "O") & "'")))
    End If
    If Len(Trim("(PTH.bt = '" & ctl_34c.Value & "' and PTH.tran_type = '" & Format(ctl_34c.Value, "O") & "') or ")) > 2 Then
        mField_70 = 0x5053b4 & Left(Trim("(PTH.bt = '" & ctl_34c.Value & "' and PTH.tran_type = '" & _
            Format(ctl_34c.Value, "O") & "') or "), Len(Trim("(PTH.bt = '" & ctl_34c.Value & _
            "' and PTH.tran_type = '" & Format(ctl_34c.Value, "O") & "') or "))) & ")"
    End If
    If Left(Trim("'" & Format(ctl_34c.Value, "O") & "'"), Len(Trim("'" & Format(ctl_34c.Value, "O") & "'"))) = "" Then
        MsgBox "Invalid Selection", 64, "Message"
        Do
            mField_60 = "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo, sum(amount) as EXCAMT " & _
                "From PTHL " & "where pthl.Tran_Type in (" & mField_6c & ") " & "  and pthl.bt = '" & _
                mField_ec & "' " & "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo "
            Call OpenRecordset(mSql, "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo, sum(amount) as EXCAMT " & _
                "From PTHL " & "where pthl.Tran_Type in (" & mField_6c & ") " & "  and pthl.bt = '" & _
                mField_ec & "' " & "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo ")
            If "" = Trim(mField_74) Then
                mField_60 = "select * from pthl " & "where Tran_Type in (" & mField_6c & ") " & _
                    "  and addons = 999 " & "  and pthl.bt = '" & mField_ec & "' " & _
                    "order by tran_type,vchno"
            Else
                mField_60 = "TRANSFORM sum(PTHL.Amount) AS [CSTAmount] " & _
                    "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "From PTHL,ADDONS " & _
                    "where pthl.bt = '" & mField_ec & "' " & "  and pthl.Tran_Type in (" & mField_6c & ") " & _
                    "  and pthl.addons in (" & mField_74 & ") " & "  and pthl.addons = addons.addons " & _
                    "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "PIVOT addons.name"
            End If
            Call OpenRecordset(mField_4c, "TRANSFORM sum(PTHL.Amount) AS [CSTAmount] " & _
                "SELECT PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "From PTHL,ADDONS " & "where pthl.bt = '" & _
                mField_ec & "' " & "  and pthl.Tran_Type in (" & mField_6c & ") " & "  and pthl.addons in (" & _
                mField_74 & ") " & "  and pthl.addons = addons.addons " & _
                "GROUP BY PTHL.id_no,PTHL.Tran_Type, PTHL.VchNo " & "PIVOT addons.name")
            mField_60 = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
                "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate " & _
                "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and " & _
                mField_70 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & _
                "  and pth.bt = '" & mField_ec & "' " & "  and PTH.Tran_Type = TRANTYPE.Tran_Type "
            If "" <> Trim(mField_68) Then
                mField_60 = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
                    "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate " & _
                    "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & _
                    "  and " & mField_70 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & _
                    "  and PTH.Bt = TRANTYPE.Bt " & "  and pth.bt = '" & mField_ec & "' " & _
                    "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & "  and PTH.TaxCode in (" & mField_68 & _
                    ") "
            End If
            mField_60 = "TRANSFORM sum(PTH.NetAmt) AS [SUmOfNetAmt] " & _
                "SELECT PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.VchDate, PTH.Acc_Code, ACCMST.Name, PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate " & _
                "From PTH, ACCMST, TRANTYPE " & "where PTH.Acc_Code in (" & gVar_18935b4 & ") " & "  and " & _
                mField_70 & " " & "  and PTH.Acc_Code = ACCMST.Acc_Code " & "  and PTH.Bt = TRANTYPE.Bt " & _
                "  and pth.bt = '" & mField_ec & "' " & "  and PTH.Tran_Type = TRANTYPE.Tran_Type " & _
                "  and PTH.TaxCode in (" & mField_68 & ") " & "  and format(vchdate,'yyyymmdd') between '" & _
                Format(ctl_354.Text, "yyyymmdd") & "' and '" & Format(ctl_350.Text, "yyyymmdd") & "' " & _
                "GROUP BY  PTH.VchDate,PTH.id_no,PTH.Tran_Type, TRANTYPE.NAME, TRANTYPE.SHORTNAME, PTH.VchNo, PTH.Acc_Code, ACCMST.Name,PTH.NetAmt, PTH.Addamt,PTH.Tax_Inv_no,PTH.Tax_Inv_date,pth.refno,pth.refdate " & _
                "PIVOT PTH.TaxCode"
            Set rs_74 = New ADODB.Recordset
            MsgBox "No Data For Inquiry", 64, "Message"
            mField_60 = "delete  from tmpcolreg"
            mField_60 = "select * from tmpcolreg"
            Call OpenRecordset(mRsTemp, "select * from tmpcolreg")
            Do
                mField_60 = "select acc_code from ptl " & "where id_no = '" & ctl_350 & "' " & _
                    "  and bt = '" & mField_ec & "' "
                Call OpenRecordset(mField_58, "select acc_code from ptl " & "where id_no = '" & ctl_350 & _
                    "' " & "  and bt = '" & mField_ec & "' ")
                mField_60 = "select * from pth " & "where id_no = '" & ctl_350 & "' " & "  and bt = '" & _
                    mField_ec & "' "
                Call OpenRecordset(mField_5c, "select * from pth " & "where id_no = '" & ctl_350 & "' " & _
                    "  and bt = '" & mField_ec & "' ")
            Loop
        Loop
        mField_60 = "select a.* from pthl a, tmpcolreg b " & "where a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons in (" & _
            mField_74 & ") "
        Call OpenRecordset(mField_4c, "select a.* from pthl a, tmpcolreg b " & "where a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons in (" & _
            mField_74 & ") ")
        Do
            Do
                If Not (IsNull(0)) Then
                    mField_60 = "'"
                End If
            Loop
        Loop
    End If
    If Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) <> "" Then
        mField_60 = "select a.* from pthl a, tmpcolreg b " & "where a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons in (" & _
            Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ") "
        Call OpenRecordset(mField_4c, "select a.* from pthl a, tmpcolreg b " & "where a.bt = b.bt " & _
            "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & "  and a.addons in (" & _
            Left(Trim(vVar_98 & ", "), Len(Trim(vVar_98 & ", "))) & ") ")
        Do
            Do
                If Not (IsNull(0)) Then
                    mField_60 = Format(ctl_350.Text, "yyyymmdd")
                End If
            Loop
        Loop
    End If
    mField_60 = "select a.* from pth a, tmpcolreg b " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno "
    Call OpenRecordset(mField_5c, "select a.* from pth a, tmpcolreg b " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno ")
    Do
        Do
            If Not (IsNull(0)) Then
                mField_60 = "'"
            End If
        Loop
    Loop
    mField_60 = "select a.* from pth a, tmpcolreg b " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno "
    Call OpenRecordset(mField_5c, "select a.* from pth a, tmpcolreg b " & "where a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno ")
End Sub

Private Sub QueryData_eba970()
    Dim sVar_58 As String
    Dim sVar_60 As String
    Dim sVar_68 As String
    Dim sVar_70 As String
    mField_60 = "FORM 201A"
    mField_60 = gDefaultTranType & " of goods to/from register dealer"
    mField_60 = "select * from addr "
    Call OpenRecordset(mField_48, 0)
    mField_60 = "select a.* " & "from tmpcolreg a " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Call OpenRecordset(0, "select a.* " & "from tmpcolreg a " & "order by format(a.vchdate,'yyyymmdd'),a.vchno")
    Do
        mField_60 = ""
        mField_60 = ctl_354.Value
        If 0x540e5c = "###0" Then
            sVar_58 = "######0.00"
            Call Proc_00705fd0()
            sVar_60 = "######0.00"
            Call Proc_00705fd0()
            sVar_68 = "######0.00"
            Call Proc_00705fd0()
        Else
            sVar_58 = "######0.00"
            Call Proc_00705fd0()
            sVar_60 = "######0.00"
            Call Proc_00705fd0()
            sVar_68 = "######0.00"
            Call Proc_00705fd0()
            sVar_70 = "######0.00"
            Call Proc_00705fd0()
        End If
    Loop
    sVar_58 = "######0.00"
    Call Proc_00705fd0()
    sVar_60 = "######0.00"
    Call Proc_00705fd0()
    sVar_68 = "######0.00"
    Call Proc_00705fd0()
    sVar_70 = "######0.00"
    Call Proc_00705fd0()
    Call Proc_0070c930()
End Sub

Private Sub QueryData_ec2f10()
    Dim sVar_54 As String
    Dim sVar_5c As String
    Dim sVar_64 As String
    Dim sVar_6c As String
    mField_60 = "FORM 201A"
    mField_60 = gDefaultTranType & " of goods to/from register dealer"
    mField_f4 = 1
    mField_60 = "select * from addr "
    Call OpenRecordset(mField_48, "select * from addr ")
    mField_60 = "select a.taxcode,sum(a.BillAmt) as billamt,sum(a.CSTAmt) as CSTAmt,sum(Field_10) as  Field_10,sum(Field_12) as  Field_12 " & _
        "from tmpcolreg a " & "group by taxcode"
    Call OpenRecordset(0, "select a.taxcode,sum(a.BillAmt) as billamt,sum(a.CSTAmt) as CSTAmt,sum(Field_10) as  Field_10,sum(Field_12) as  Field_12 " & _
        "from tmpcolreg a " & "group by taxcode")
    Do
        mField_60 = "select * from taxcode " & "where taxcode = '" & ctl_354.Value & "'"
        Call OpenRecordset(0, "select * from taxcode " & "where taxcode = '" & ctl_354.Value & "'")
        mField_60 = ""
        mField_60 = ctl_354.Value
        If 0x540e5c = ctl_354.Value Then
            sVar_54 = "######0.00"
            Call Proc_00705fd0()
            sVar_5c = "######0.00"
            Call Proc_00705fd0()
            sVar_64 = "######0.00"
            Call Proc_00705fd0()
        Else
            sVar_54 = "######0.00"
            Call Proc_00705fd0()
            sVar_5c = "######0.00"
            Call Proc_00705fd0()
            sVar_64 = "######0.00"
            Call Proc_00705fd0()
            sVar_6c = "######0.00"
            Call Proc_00705fd0()
        End If
    Loop
    sVar_54 = "######0.00"
    Call Proc_00705fd0()
    sVar_5c = "######0.00"
    Call Proc_00705fd0()
    sVar_64 = "######0.00"
    Call Proc_00705fd0()
    sVar_6c = "######0.00"
    Call Proc_00705fd0()
    Call Proc_0070c930()
End Sub

Private Sub QueryData_ec8c90()
    Dim sVar_58 As String
    Dim sVar_60 As String
    Dim sVar_68 As String
    mField_60 = "FORM 201A"
    mField_60 = gDefaultTranType & " of goods to/from register dealer"
    mField_60 = "select * from addr "
    Call OpenRecordset(mField_48, "select * from addr ")
    mField_60 = "select a.* " & "from tmpcolreg a " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Call OpenRecordset(0, "select a.* " & "from tmpcolreg a " & "order by format(a.vchdate,'yyyymmdd'),a.vchno")
    Do
        mField_60 = ""
        mField_60 = ctl_354.Value
        If 0x540e5c = "###0" Then
            sVar_58 = "######0.00"
            Call Proc_00705fd0()
            sVar_60 = "######0.00"
            Call Proc_00705fd0()
            sVar_68 = "######0.00"
            Call Proc_00705fd0()
        Else
            sVar_58 = "######0.00"
            Call Proc_00705fd0()
            sVar_60 = "######0.00"
            Call Proc_00705fd0()
            sVar_68 = "######0.00"
            Call Proc_00705fd0()
        End If
    Loop
    sVar_58 = "######0.00"
    Call Proc_00705fd0()
    sVar_60 = "######0.00"
    Call Proc_00705fd0()
    sVar_68 = "######0.00"
    Call Proc_00705fd0()
    Call Proc_0070c930()
End Sub
