VERSION 5.00
Begin VB.Form frmSalPurReg
   Caption         =   "frmSalPurReg"
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin VB.Label lbl_30c
   End
   Begin MSFlexGridLib.MSFlexGrid msf_310
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_32c
   End
End
Attribute VB_Name = "frmSalPurReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSalPurReg (Forms/Reports_Registers_Stock_Tax/frmSalPurReg.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_10c As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_150 As Variant
Private mField_154 As Variant
Private mField_1ec As Variant
Private mField_1f4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_5a As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_977df0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_120 As Variant
    Dim vVar_c4 As Variant
    If pArg1 = 3 Then
    Else
        If pArg1 = 2 Then
        Else
            If gVar_18935ac = "" Then
                MsgBox " No data", 0, "Accurate Message"
            Else
                CrystalReport_32c.DataFiles(0) = gDataPath & "Accurate.mdb"
                CrystalReport_32c.ReportFileName = App.Path & "\Reports\SalePurReg.rpt"
                CrystalReport_32c.Value = gConStr
                CrystalReport_32c.UserName = "admin"
                CrystalReport_32c.Password = gDbPassword
                CrystalReport_32c.Value = "mCompName =  '" & gCompName & "'"
                CrystalReport_32c.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
                CrystalReport_32c.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
                If gDefaultTranType = "Purchase" Then
                    CrystalReport_32c.SelectionFormula = "' "
                Else
                    CrystalReport_32c.SelectionFormula = vVar_120
                End If
                CrystalReport_32c.Value = "PorS = 'SL'"
                CrystalReport_32c.Value = vVar_c4
                CrystalReport_32c.Value = (("FROM " + Trim(ctl_328.Text)) + " To ")
                CrystalReport_32c.Value = "'"
                sVar_28 = 0x5126b0
                Call Proc_007171b0()
                CrystalReport_32c.Action = 1
            End If
        End If
    End If
End Sub

Private Sub Proc_00979490()
    If 0 <> "Select &All" Then
        Do
            If mField_5a <= msf_310 Then
                mField_5a = msf_310
            End If
        Loop
    End If
    Do
        mField_5a = msf_310
    Loop
End Sub

Private Sub QueryData_979980()
    Dim rs_1c As ADODB.Recordset
    Dim vVar_98 As Variant
    Dim vVar_e8 As Variant
    Call Proc_00703b80()
    mField_48 = "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    mField_5a = 1
    Do
        If 1 <= vVar_e8 Then
            rs_1c.MoveNext
            mField_5a = rs_1c
        End If
    Loop
    CrystalReport1.Text = vVar_98
End Sub

Private Sub QueryData_97a130()
    Dim sVar_30 As String
    Dim vVar_24c As Variant
    Dim vVar_30 As Variant
    Dim vVar_34 As Variant
    mField_48 = "select a.*,b.name " & "from inf a, accmst b " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport1.Text, "yyyymmdd") & "' " & _
        "  and b.acc_code = a.acc_code  and a.tran_type in (mtrantype)" & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Call OpenRecordset(mRsAux, "select a.*,b.name " & "from inf a, accmst b " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport1.Text, "yyyymmdd") & "' " & _
        "  and b.acc_code = a.acc_code  and a.tran_type in (mtrantype)" & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "order by format(a.vchdate,'yyyymmdd'),a.vchno")
    If Not (mRsAux.RecordCount) Then
        MsgBox "No Data For Printing", 64, "Message"
    End If
    mField_48 = "select sum(a.tran_amt)as taxamt,a.taxcode " & "from inf a, accmst b " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport1.Text, "yyyymmdd") & "' " & _
        "  and b.acc_code = a.acc_code and a.tran_type in (mtrantype)" & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "group by a.taxcode "
    Call OpenRecordset(mRsCheck, "select sum(a.tran_amt)as taxamt,a.taxcode " & "from inf a, accmst b " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_328.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport1.Text, "yyyymmdd") & "' " & _
        "  and b.acc_code = a.acc_code and a.tran_type in (mtrantype)" & "  and a.bt = '" & _
        IIf(0, "SL", "PU") & "' " & "group by a.taxcode ")
    mField_48 = "select * from addr order by acc_code"
    Call OpenRecordset(mRsTemp, "select * from addr order by acc_code")
    sVar_30 = 0x5126b0
    Call GetPrintSetup()
    mField_4c = 0x5126b0
    Do
        If Not 8.EOF Then
            mSql = Format(8!vchdate, "dd/mm/yy")
            Call Proc_00705520()
            mSql = mSql
            Call Proc_00705520()
            mSql = mSql
            Call Proc_00705520()
            mSql = mSql
            Call Proc_00705520()
            mSql = mSql
            Call Proc_00705520()
            mSql = mSql
            sVar_30 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mSql = mSql
            If Len(8!Naration) > 30 Then
                Do
                    If 31 <= Len(8!Naration) Then
                        If 105 <> 1 Then
                            If Not (mRsAux.RecordCount) Then
                                If 105 = 0 Then
                                    Call Proc_00705520()
                                    mSql = lvw_304!cst_no
                                End If
                            End If
                        End If
                        Call Proc_00705520()
                        mSql = Mid(8!Naration, 31, 30)
                    End If
                Loop
            End If
        End If
        If 1 <> 0 Then
            If Not (mRsAux.RecordCount) Then
                If 65 = 0 Then
                    Call Proc_00705520()
                    mSql = lvw_304!cst_no
                End If
            End If
        End If
        mRsAux.MoveNext
    Loop
    sVar_30 = "Grand Total : "
    Call Proc_00705520()
    mSql = vVar_30
    sVar_30 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_34
    Do
        If Not mRsCheck.EOF Then
            mSql = IIf("", "", mRsCheck!taxcode)
            sVar_30 = "#######0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mSql = vVar_24c
            mRsCheck.MoveNext
        End If
    Loop
    sVar_30 = "Grand  : "
    Call Proc_00705520()
    mSql = vVar_30
    sVar_30 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mSql = vVar_34
End Sub

Private Sub Proc_0097cc60()
    Dim vVar_124 As Variant
    mField_56 = gCompAdr1 & "'" & gCompAdr2
    mSql = gCompAdr3 & "'" & gCompCity
    Call Proc_00705520()
    mSql = vVar_124
    mSql = gDefaultTranType & " Register From " & Format(ctl_328.Text, "dd/mm/yyyy") & " To " & _
        Format(CrystalReport1.Text, "dd/mm/yyyy")
    Call Proc_00705520()
    mSql = mSql
End Sub

Private Sub Proc_0097d480()
    Dim vVar_124 As Variant
    Dim vVar_14 As Variant
    mField_56 = gCompAdr1 & "'" & gCompAdr2
    mSql = gCompAdr3 & "'" & gCompCity
    Call Proc_00705520()
    mSql = vVar_124
    mSql = gDefaultTranType & " Register Summary From " & Format(ctl_328.Text, "dd/mm/yyyy") & " To " & _
        Format(CrystalReport1.Text, "dd/mm/yyyy")
    Call Proc_00705520()
    mSql = vVar_14
End Sub
