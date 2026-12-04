VERSION 5.00
Begin VB.Form frmTDSlParty
   Caption         =   "frmTDSlParty"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin VB.CheckBox chk_acc_code
   End
End
Attribute VB_Name = "frmTDSlParty"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTDSlParty (Forms/Reports_Registers_Stock_Tax/frmTDSlParty.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 9)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_62 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_ffb330(ByRef pArg1 As Variant)
    Dim sVar_114 As String
    Dim sVar_118 As String
    Dim sVar_18 As String
    If pArg1 = 3 Then
    Else
        mField_4e = 1
    End If
    mField_48 = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mField_48 = "select * from ldr1"
    Call OpenRecordset(mRsCheck, "select * from ldr1")
    If gVar_18935bc = "PA" Then
        Do
            mRsCheck.AddNew
            mRsCheck!acc_code = ctl_328.Value
            mRsCheck.Update
        Loop
    End If
    Do
        mRsCheck.AddNew
        mRsCheck!acc_code = 0
        mRsCheck.Update
    Loop
    mRsCheck.Close
    If gVar_18935b4 = "" Then
        MsgBox "No data To Display", 64, "Message"
    Else
        sVar_114 = mSql
        If mSql = "Sales" Then
            sVar_18 = 0
            Call Proc_00984b00()
        Else
            If mSql = "Purchase" Then
                Call Proc_00986910()
            Else
                If mSql = "Journal Voucher" Then
                    Call Proc_0098d650()
                Else
                    If mSql = "Debit Note" Then
                        Do
                            Call Proc_0098e6e0()
                        Loop
                        Call Proc_0098f690()
                        Call Proc_00990e70()
                        Call Proc_00992650()
                        Call Proc_0098aa60()
                        Do
                            MsgBox "Under Devlopment", 0
                            sVar_118 = mSql
                            Call Proc_00981d00()
                            MsgBox "Under Devlopment", 0
                            Call Proc_00999cc0()
                        Loop
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub QueryData_ffc990()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_1c As Variant
    Dim vVar_20 As Variant
    Call Proc_00703b80()
    mSql = gDefaultTranType
    If gDefaultTranType = "Purchase" Then
        If gDefaultTranType = "Purchase" Then
            mField_48 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
                "  and (acc_type = '02' or acc_type = '52') " & "  and sys_flag <> 'Y' " & "order by name"
        Else
            mField_48 = mField_48 & mRsAux & "  and (acc_type = '01' or acc_type = '51') " & _
                "  and sys_flag <> 'Y' " & "order by name"
        End If
        Call OpenRecordset(mRsAux, mField_48 & mRsAux & "  and (acc_type = '01' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name")
    End If
    If gDefaultTranType = "CashBank" Then
        mField_48 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and acc_type between '03' and '04' " & "  and sys_flag <> 'Y' " & "order by name")
        ctl_328.WindowTitle = 1
        ctl_328.Value = "ALL CASH / BANK"
        Do
            If Not mRsAux.EOF Then
                ctl_328.WindowTitle = ctl_328.WindowTitle
                ctl_328.Value = mRsAux!Name
                ctl_328.Value = 0x4f66c0
                mRsAux.MoveNext
            End If
        Loop
    End If
    If gDefaultTranType = "Payment" Then
        mField_48 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name")
    End If
    If gDefaultTranType = "Receipt" Then
        mField_48 = "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name"
        Call OpenRecordset(mRsAux, "Select * from accmst " & "where grp_flag <> 'Y' " & _
            "  and (acc_type = '02' or acc_type = '01' or acc_type = '52' or acc_type = '51') " & _
            "  and sys_flag <> 'Y' " & "order by name")
    End If
    If 0x505e90 = Left(gDefaultTranType, 3) Then
        mField_48 = "Select * from trantype order by bt,name"
    Else
        If gVar_18935bc = "RE" Then
            mField_48 = "Select * from trantype " & "where bt = '" & gVar_18935bc & "' " & "order by bt,name"
        Else
            mField_48 = vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name"
        End If
    End If
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open vVar_20 & vVar_1c & gVar_18935bc & "' " & "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_328.WindowTitle = 1
    ctl_328.Value = "ALL BOOK"
    ctl_328.WindowTitle = 1
    mField_4c = 1
    Do
        If rs_2c!bt <> "" Then
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = rs_2c!bt
            If "SL" = rs_2c!bt Then
                ctl_328.Value = "SALES"
            End If
            If "PU" = rs_2c!bt Then
                ctl_328.Value = "PURCHASE"
            End If
            If "RE" = rs_2c!bt Then
                ctl_328.Value = "RECEIPT"
            End If
            If "PA" = rs_2c!bt Then
                ctl_328.Value = "PAYMENT"
            End If
            If "JV" = rs_2c!bt Then
                ctl_328.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_2c!bt Then
                ctl_328.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_2c!bt Then
                ctl_328.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_2c!bt Then
                ctl_328.Value = "CASH/BANK"
            End If
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = rs_2c!bt
            ctl_328.Value = ("     " + rs_2c!Name)
        Else
            ctl_328.WindowTitle = ctl_328.Value
            ctl_328.Value = rs_2c!bt
            ctl_328.Value = ("     " + rs_2c!Name)
        End If
        ctl_328.Value = rs_2c!tran_type
        rs_2c.MoveNext
        mField_4c = rs_2c
    Loop
    ctl_328.Value = 0
    ctl_328.Value = 3525
    ctl_328.Value = 0
End Sub

Private Sub Proc_01001070()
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
    Call Error_Log("frmTDSlParty", "Proc_01001070", Err.Number, Err.Description)
End Sub

Private Sub QueryData_1001ae0()
    Dim sVar_5c As String
    Dim sVar_64 As String
    Dim sVar_6c As String
    mField_48 = "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
        "       b.name,c.shortname " & "from inf a, accmst b, trantype c, ldr1 d " & _
        "where a.acc_code = d.acc_code " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & _
        "  and a.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & _
        "  and a.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and a.bt = '" & _
        gVar_18935bc & "' " & "order by b.name,a.vchdate,a.vchno"
    Call OpenRecordset(mRsTemp, "select a.bt,a.id_no,a.tran_type,a.acc_code,a.vchdate,a.vchno,a.refno,a.refdate,a.naration,a.taxcode,a.tran_amt, " & _
        "       b.name,c.shortname " & "from inf a, accmst b, trantype c, ldr1 d " & _
        "where a.acc_code = d.acc_code " & "  and a.acc_code = b.acc_code " & "  and a.bt = c.bt " & _
        "  and a.tran_type = c.tran_type " & "  and a.tran_type in (" & gVar_18935b0 & ") " & _
        "  and a.VchDate >= cdate('" & Format(ctl_310.Text, "dd-MMM-yyyy") & " " & _
        "  and a.VchDate <= cdate('" & Format(ctl_30c.Text, "dd-MMM-yyyy") & " " & "  and a.bt = '" & _
        gVar_18935bc & "' " & "order by b.name,a.vchdate,a.vchno")
    mField_48 = "select * from addr"
    Call OpenRecordset(mField_44, "select * from addr")
    sVar_5c = "'"
    Call GetPrintSetup()
    mField_58 = "'"
    sVar_5c = 0
    Do
        Call Proc_00998c10()
        Do
            If ctl_310.Text = ctl_310.Text Then
                sVar_5c = "#######0.00"
                Call Proc_00705fd0()
                sVar_64 = "##0.00"
                Call Proc_00705fd0()
                sVar_6c = "#######0.00"
                Call Proc_00705fd0()
            End If
        Loop
        sVar_5c = "#######0.00"
        Call Proc_00705fd0()
        sVar_64 = "#######0.00"
        Call Proc_00705fd0()
        mField_60 = Me
        If Me > 60 Then
            sVar_5c = 0
        End If
    Loop
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
    sVar_64 = "#######0.00"
    Call Proc_00705fd0()
    Do
        If mRsTemp < 0 Then
            mRsTemp = mRsTemp
        End If
        sVar_5c = "#######0.00"
        Call Proc_00705fd0()
        sVar_64 = "##0.00"
        Call Proc_00705fd0()
        sVar_6c = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00998c10()
        sVar_5c = 0
        If mRsTemp < 0 Then
            mRsTemp = mRsTemp
        End If
    Loop
    sVar_5c = "#######0.00"
    Call Proc_00705fd0()
    sVar_64 = "#######0.00"
    Call Proc_00705fd0()
End Sub
