VERSION 5.00
Begin VB.Form frmJvReg
   Caption         =   "frmJvReg"
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmJvReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmJvReg (Forms/Reports_Registers_Stock_Tax/frmJvReg.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_8f13f0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    Dim vVar_40 As Variant
    Dim vVar_e4 As Variant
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
            CrystalReport1.Value = "fdt;date(" & Format(ctl_310.Text, "yyyy,mm,dd") & ");TRUE"
            CrystalReport1.Value = "tdt;date(" & Format(ctl_30c.Text, "yyyy,mm,dd") & ");TRUE"
            CrystalReport1.Value = ctl_314.Value
            CrystalReport1.Value = vVar_e4
            CrystalReport1.Value = vVar_40
            CrystalReport1.Value = gCompAdr2
            CrystalReport1.Value = gCompCity
            sVar_28 = 0x50cc24
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
End Sub

Private Sub PrintReport_8f2460()
    Dim rs_20 As ADODB.Recordset
    Call Proc_00703b80()
    mRsTemp = "Select * from trantype " & "where bt = 'JV' " & "order by bt,name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from trantype " & "where bt = 'JV' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_314.ReportFileName = "tran_type"
End Sub

Private Sub QueryData_8f2800()
    Dim sVar_38 As String
    Dim vVar_208 As Variant
    Dim vVar_34 As Variant
    Dim vVar_38 As Variant
    mRsTemp = "select a.*,b.naration as infnar,b.refNo,b.refdate,c.name " & "from eff a,inf b, accmst c " & _
        "where a.bt = 'JV' " & "  and b.bt = 'JV' " & "  and a.tran_type = '" & ctl_314.Value & "' " & _
        "  and b.tran_type = '" & ctl_314.Value & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_310.Text, "yyyymmdd") & "' and '" & Format(ctl_30c.Text, "yyyymmdd") & "' " & _
        "  and a.acc_code = c.acc_code " & "  and a.vchno = b.vchno " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Call OpenRecordset(mRsAux, 0)
    sVar_38 = 0x50cc24
    Call GetPrintSetup()
    mField_44 = 0x50cc24
    Do
        If Not mRsAux.EOF Then
            mField_48 = mRsAux!VchNo
            Call Proc_00705520()
            mField_48 = Format(mRsAux!vchdate, "dd/mm/yy")
            Call Proc_00705520()
            mField_48 = mRsAux!refno
            Call Proc_00705520()
            mField_48 = Format(mRsAux!refdate, "dd/mm/yy")
            mField_48 = ""
            Call Proc_00705520()
            mField_48 = vVar_208
            Call Proc_00705520()
            mField_48 = vVar_38
            If "C" = mRsAux!dbcr Then
                sVar_38 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_48 = vVar_208
            Else
                sVar_38 = "#######0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_48 = vVar_208
            End If
            Do
                If 31 <= vVar_208 Then
                    mField_48 = ""
                    Call Proc_00705520()
                    mField_48 = Mid(mRsAux!Naration, 31, 30)
                End If
            Loop
        End If
        mRsAux.MoveNext
    Loop
    Me = ""
    sVar_38 = "GRAND TOTAL : "
    Call Proc_00705520()
    Me = "GRAND TOTAL : "
    sVar_38 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    Me = vVar_34
    sVar_38 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    Me = vVar_208
End Sub

Private Sub Proc_008f4720()
    Dim vVar_114 As Variant
    mField_4e = gCompAdr1 & "'" & gCompAdr2
    mField_48 = gCompAdr3 & "'" & gCompCity
    Call Proc_00705520()
    mField_48 = vVar_114
    mField_48 = "JV Register From " & Format(ctl_310.Text, "dd/mm/yyyy") & " To " & _
        Format(ctl_30c.Text, "dd/mm/yyyy")
    Call Proc_00705520()
    mField_48 = mField_48
End Sub
