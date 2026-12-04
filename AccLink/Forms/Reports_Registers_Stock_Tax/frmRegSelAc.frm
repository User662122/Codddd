VERSION 5.00
Begin VB.Form frmRegSelAc
   Caption         =   "frmRegSelAc"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin VB.CommandButton cmd_310
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin MSComctlLib.ListView lvw_318
   End
   Begin MSComctlLib.ListView lvw_31c
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ProgressBar prg_32c
   End
   Begin MSComctlLib.ListView lvw_330
   End
   Begin VB.CheckBox chk_acc_code
   End
End
Attribute VB_Name = "frmRegSelAc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRegSelAc (Forms/Reports_Registers_Stock_Tax/frmRegSelAc.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_100 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4a As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_5e As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_e07b50(ByRef pArg1 As Variant)
    Dim sVar_124 As String
    Dim sVar_128 As String
    If pArg1 = 3 Then
    Else
        mField_4a = 1
    End If
    mField_44 = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mField_44 = "select * from ldr1"
    Call OpenRecordset(mRsCheck, "select * from ldr1")
    Do
        mRsCheck.AddNew
        mRsCheck!acc_code = ctl_348.Value
        mRsCheck.Update
    Loop
    If gVar_18935b4 = "" Then
        MsgBox "No Data For Display", 64, "Message"
    Else
        sVar_124 = mField_4c
        If mField_4c = "Sales" Then
        Else
            If mField_4c = "Purchase" Then
                Call Proc_00981d00()
                Call Proc_009833b0()
            Else
                MsgBox "Under Devlopment", 0
                If pArg1 > 2 Then
                    If pArg1 = 3 Then
                        sVar_128 = mField_4c
                    End If
                End If
                Call Proc_00999cc0()
            End If
        End If
    End If
End Sub

Private Sub QueryData_e08d30()
    Dim rs_38 As ADODB.Recordset
    Dim vVar_1c As Variant
    Dim vVar_20 As Variant
    Call Proc_00703b80()
    mField_4c = gDefaultTranType
    If gDefaultTranType = "Purchase" Then
        mField_44 = "Select * from accmst " & "where grp_flag <> 'Y' " & "  and acc_type <> '01' " & _
            "  and acc_type <> '02' " & "  and acc_type <> '51' " & "  and acc_type <> '52' " & _
            "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type <> '01' " & "  and acc_type <> '02' " & "  and acc_type <> '51' " & _
            "  and acc_type <> '52' " & "  and sys_flag <> 'Y' " & "order by name")
    Else
    End If
    If gDefaultTranType = "CashBank" Then
        mField_44 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_348.WindowTitle = 1
        ctl_348.Value = "ALL CASH / BANK"
        Do
            If Not mRsAux.EOF Then
                ctl_348.WindowTitle = ctl_348.WindowTitle
                ctl_348.Value = mRsAux!Name
                ctl_348.Value = 0x4f66c0
                mRsAux.MoveNext
            End If
        Loop
    End If
    If gDefaultTranType = "Payment" Then
        mField_44 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name")
    End If
    If gDefaultTranType = "Receipt" Then
        mField_44 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name")
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_44 = "Select * from trantype order by bt,name"
    Else
        If gVar_18935bc = "RE" Then
            mField_44 = "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"
        Else
            mField_44 = vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name"
        End If
    End If
    Set rs_38 = New ADODB.Recordset
    rs_38.Open vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_348.WindowTitle = 1
    ctl_348.Value = "ALL BOOK"
    ctl_348.WindowTitle = 1
    mField_48 = 1
    Do
        ctl_348.WindowTitle = ctl_348.WindowTitle
        ctl_348.Value = rs_38!bt
        If "SL" = rs_38!bt Then
            ctl_348.Value = "SALES"
        End If
        If "PU" = rs_38!bt Then
            ctl_348.Value = "PURCHASE"
        End If
        If "RE" = rs_38!bt Then
            ctl_348.Value = "RECEIPT"
        End If
        If "PA" = rs_38!bt Then
            ctl_348.Value = "PAYMENT"
        End If
        If "JV" = rs_38!bt Then
            ctl_348.Value = "JOURNAL VOUCHER"
        End If
        If "DN" = rs_38!bt Then
            ctl_348.Value = "CREDIT NOTE"
        End If
        If "CN" = rs_38!bt Then
            ctl_348.Value = "DEBIT NOTE"
        End If
        If 0x4f66c0 = rs_38!bt Then
            ctl_348.Value = "CASH/BANK"
        End If
        ctl_348.WindowTitle = ctl_348.WindowTitle
        ctl_348.Value = rs_38!bt
        ctl_348.Value = ("     " + rs_38!Name)
        ctl_348.WindowTitle = ctl_348.Value
        ctl_348.Value = rs_38!bt
        ctl_348.Value = ("     " + rs_38!Name)
        ctl_348.Value = rs_38!tran_type
        rs_38.MoveNext
        mField_48 = rs_38
    Loop
    ctl_348.Value = 0
    ctl_348.Value = 3525
    ctl_348.Value = 0
End Sub

Private Sub Proc_00e0dab0()
    Dim vVar_110 As Variant
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    mRsAux.MoveFirst
    Do
        If Not mRsAux.EOF Then
            mRsAux.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_110) & vVar_24, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmRegSelAc", "Proc_00e0dab0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_e0e520()
    Dim sVar_58 As String
    Dim sVar_60 As String
    Dim sVar_68 As String
    mField_60 = 1
    mField_60 = 2
    mField_44 = "select e.name,a.bt,a.id_no,b.acc_code,d.name as nameA,a.vchno,a.vchdate,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
        "       c.shortname,b.tran_qty,tran_nos " & _
        "from inf a, ptl b, trantype c, accmst d, accmst e, ldr1 f " & "where a.bt = b.bt " & _
        "  and a.id_no = b.id_no " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.acc_code = d.acc_code " & "  and b.acc_code = e.acc_code " & "  and a.tran_type in (" & _
        gVar_18935b0 & ") " & "  and a.VchDate >= cdate('" & Format(ctl_350.Text, "dd-MMM-yyyy") & " " & _
        "  and a.VchDate <= cdate('" & Format(ctl_34c.Text, "dd-MMM-yyyy") & " " & _
        "  and b.acc_code = f.acc_code " & "  and b.bt = '" & gVar_18935bc & "' " & "  and b.line_no = 1 " & _
        "order by e.name,a.vchdate,a.bt,a.id_no,a.vchno"
    Call OpenRecordset(mRsTemp, "select e.name,a.bt,a.id_no,b.acc_code,d.name as nameA,a.vchno,a.vchdate,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
        "       c.shortname,b.tran_qty,tran_nos " & _
        "from inf a, ptl b, trantype c, accmst d, accmst e, ldr1 f " & "where a.bt = b.bt " & _
        "  and a.id_no = b.id_no " & "  and a.bt = c.bt " & "  and a.tran_type = c.tran_type " & _
        "  and a.acc_code = d.acc_code " & "  and b.acc_code = e.acc_code " & "  and a.tran_type in (" & _
        gVar_18935b0 & ") " & "  and a.VchDate >= cdate('" & Format(ctl_350.Text, "dd-MMM-yyyy") & " " & _
        "  and a.VchDate <= cdate('" & Format(ctl_34c.Text, "dd-MMM-yyyy") & " " & _
        "  and b.acc_code = f.acc_code " & "  and b.bt = '" & gVar_18935bc & "' " & "  and b.line_no = 1 " & _
        "order by e.name,a.vchdate,a.bt,a.id_no,a.vchno")
    sVar_58 = "'"
    Call GetPrintSetup()
    mField_54 = "'"
    sVar_58 = 0
    Do
        Do
            If mRsTemp.EOF Then
                If 2 = 0 Then
                    sVar_58 = "#######0.00"
                    Call Proc_00705fd0()
                Else
                End If
                If 2 = 1 Then
                    sVar_58 = "#######0.00"
                    Call Proc_00705fd0()
                End If
                If 2 = 2 Then
                    sVar_58 = "#######0.00"
                    Call Proc_00705fd0()
                End If
            End If
            sVar_58 = 0
            If IsNull(0) Then
                sVar_58 = 0
            End If
        Loop
        If mRsTemp.EOF Then
            If 2 = 2 Then
                sVar_58 = "#######0.00"
                Call Proc_00705fd0()
            Else
                sVar_58 = "#######0.00"
                Call Proc_00705fd0()
                sVar_58 = "####0"
                Call Proc_00705fd0()
                sVar_60 = "#######0.00"
                Call Proc_00705fd0()
                sVar_68 = "#######0.00"
                Call Proc_00705fd0()
            End If
        End If
    Loop
    If mRsTemp.EOF Then
        If 2 = 2 Then
            sVar_58 = "#######0.00"
            Call Proc_00705fd0()
        Else
            sVar_58 = "#######0.00"
            Call Proc_00705fd0()
            sVar_58 = "####0"
            Call Proc_00705fd0()
            sVar_60 = "#######0.00"
            Call Proc_00705fd0()
            sVar_68 = "#######0.00"
            Call Proc_00705fd0()
        End If
    End If
End Sub
