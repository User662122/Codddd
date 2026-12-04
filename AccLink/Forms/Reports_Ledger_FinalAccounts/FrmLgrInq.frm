VERSION 5.00
Begin VB.Form FrmLgrInq
   Caption         =   "FrmLgrInq"
   Begin VB.Label lbl_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin VB.Label lbl_308
   End
   Begin VB.Label lbl_30c
   End
   Begin VB.TextBox txt_310
   End
   Begin VB.TextBox txt_314
   End
   Begin VB.TextBox txt_318
   End
   Begin VB.TextBox txt_31c
   End
End
Attribute VB_Name = "FrmLgrInq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmLgrInq (Forms/Reports_Ledger_FinalAccounts/FrmLgrInq.frm)
' SQL/ADO Procs : 7 (Total Procedures in Binary: 17)
' =============================================================================

Private mField_10c As Variant
Private mField_1a4 As Variant
Private mField_1c8 As Variant
Private mField_2b0 As Variant
Private mField_30 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_6e As Variant
Private mField_70 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00725320()
    If "" <> Trim(0x18930f8) Then
        mRsAux.MoveFirst
        MsgBox "Account Name Not Found In Master", 64, "Message"
        If "C" = "Account Name Not Found In Master" Then
        Else
            txt_314.Text = Format(0, "######0.00 Cr")
        End If
    End If
End Sub

Private Sub Proc_00725a30(ByRef pArg1 As Variant)
    If pArg1 = 13 Then
        mRsAux.MoveFirst
        MsgBox "Account Not Found In Master", 64, "Message"
        If "C" = "Account Not Found In Master" Then
            If Format(0, "######0.00 Db") < 0 Then
                txt_314.Text = Format(0, "######0.00 Cr")
            End If
        End If
    End If
End Sub

Private Sub Proc_007261b0()
    If Not ("" = Trim(ctl_328.Value)) Then
        txt_314.Text = ""
        txt_31c.Text = ""
        txt_310.Text = ""
        txt_318.Text = ""
        mRsAux.MoveFirst
        MsgBox "Account Not Found In Master", 64, "Message"
        mField_8c = "Account Not Found In Master"
    End If
End Sub

Private Sub QueryData_726f50()
    Dim sVar_1c As String
    Dim vVar_18 As Variant
    Dim vVar_58 As Variant
    Dim vVar_a8 As Variant
    Dim vVar_b8 As Variant
    sVar_1c = " (month(a.vchdate) = "
    mRsAux.MoveFirst
    mField_8c = ctl_328!acc_code
    mField_88 = 0x3ff00000
    Do
        mField_a4 = Mid(mField_90, vVar_58, ctl_328!acc_code)
    Loop
    If -1 <> 0 Then
        If gDbType = 0 Then
            mField_70 = "select a.*,b.refno,b.refdate from eff a, inf b " & "where a.acc_code = '" & _
                ctl_328!acc_code & "' " & "  and " & " (month(a.vchdate) = " & _
                IIf(vVar_18, " or month(a.vchdate) = ", "") & "Val(" & _
                Val(Mid(mField_90, vVar_58, ctl_328!acc_code)) & ")" & ")" & _
                "  and format(a.vchdate,'yyyymmdd') between '" & Format(gSeries, "yyyymmdd") & "' and '" & _
                Format(vVar_a8, "yyyymmdd") & "' " & "  and a.bt = b.bt " & _
                "  and a.tran_type = b.tran_type " & "  and a.vchno = b.vchno " & _
                "order by format(a.vchdate,'yyyymmdd'),a.vchno"
        Else
            mField_70 = "select * from eff " & "where acc_code = '" & ctl_328!acc_code & "' " & _
                "  and month(vchdate) in (" & _
                Left(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & _
                "'", Len(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & "'")) & ") " & _
                "  and convert(varchar,vchdate,112) >= '" & Format(gSeries, "yyyymmdd") & "' " & _
                "  and convert(varchar,vchdate,112) <= '" & Format(vVar_b8, "yyyymmdd") & "' " & _
                "order by convert(varchar,vchdate,112),vchno"
        End If
        Call OpenRecordset(mRsTemp, "select * from eff " & "where acc_code = '" & ctl_328!acc_code & "' " & _
            "  and month(vchdate) in (" & _
            Left(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & _
            "'", Len(Trim(Format(Val(Mid(mField_90, vVar_58, ctl_328!acc_code)), "0")) & "'")) & ") " & _
            "  and convert(varchar,vchdate,112) >= '" & Format(gSeries, "yyyymmdd") & "' " & _
            "  and convert(varchar,vchdate,112) <= '" & Format(vVar_b8, "yyyymmdd") & "' " & _
            "order by convert(varchar,vchdate,112),vchno")
    End If
End Sub

Private Sub QueryData_727eb0()
    Dim vVar_30 As Variant
    Dim vVar_4c As Variant
    On Error GoTo ErrHandler
    If vVar_30 <> "SL" Then
        If 0 <> "PU" Then
            Me = "select * from trantype " & "where bt = 'PU' " & "  and name = '" & gVar_1893120 & "'"
            Call OpenRecordset("select * from trantype " & "where bt = 'PU' " & "  and name = '" & _
                gVar_1893120 & "'", "select * from trantype " & "where bt = 'PU' " & "  and name = '" & _
                gVar_1893120 & "'")
            Me = "select * from receiptmst " & "where receiptdocno = '" & "select * from trantype " & _
                "where bt = 'PU' " & "' " & "  and tran_type = '" & vVar_4c & "' " & "  and bt = 'PU' "
            Call OpenRecordset("select * from receiptmst " & "where receiptdocno = '" & _
                "select * from trantype " & "where bt = 'PU' " & "' " & "  and tran_type = '" & vVar_4c & _
                "' " & "  and bt = 'PU' ", "select * from receiptmst " & "where receiptdocno = '" & _
                "select * from trantype " & "where bt = 'PU' " & "' " & "  and tran_type = '" & vVar_4c & _
                "' " & "  and bt = 'PU' ")
        End If
    End If
    If mField_4c.RecordCount <> 400 Then
        MsgBox "You Are Already Open Selected Form", 64, "Can''t Show This Entry"
    Else
        MsgBox CStr(mField_4c.RecordCount) & " :- " & "select * from receiptmst " & _
            "where receiptdocno = '", 16, "Error"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("FrmLgrInq", "QueryData_727eb0", Err.Number, Err.Description)
End Sub

Private Sub QueryData_72bfc0()
    Dim rs_20 As ADODB.Recordset
    Call Proc_00703b80()
    mField_90 = "04 05 06 07 08 09 10 11 12 01 02 03"
    mField_70 = "Select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from accmst " & "where grp_flag <> 'Y' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    mField_8c = rs_20!acc_code
    mField_6e = 1
End Sub

Private Sub QueryData_72d790()
    Dim sVar_34 As String
    Dim vVar_e4 As Variant
    Dim vVar_f4 As Variant
    If gDbType = 0 Then
        mField_70 = "SELECT eff.Acc_Code, month(eff.vchdate) AS Mnt, " & _
            "Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, " & "Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT From eff " & _
            "where acc_code = '" & mField_8c & "'" & "  and format(vchdate,'yyyymmdd') between '" & _
            Format(gSeries, "yyyymmdd") & "' and '" & Format(vVar_e4, "yyyymmdd") & "' " & _
            "GROUP BY eff.Acc_Code, month(eff.vchdate) "
    Else
        mField_70 = 10 & "       dbamt = Sum(convert(float,case dbcr when 'D' then tran_amt else 0 end)), " & _
            "       cramt = Sum(convert(float,case dbcr when 'C' then tran_amt else 0 end)) " & "From eff " & _
            "where acc_code = '" & mField_8c & "'" & "  and convert(varchar,vchdate,112) >= '" & _
            Format(gSeries, "yyyymmdd") & "' " & "  and convert(varchar,vchdate,112) <= '" & _
            Format(vVar_f4, "yyyymmdd") & "' " & "GROUP BY eff.Acc_Code, month(eff.vchdate) "
    End If
    Set mField_48 = New ADODB.Recordset
    Call OpenRecordset(mField_48, 10 & _
        "       dbamt = Sum(convert(float,case dbcr when 'D' then tran_amt else 0 end)), " & _
        "       cramt = Sum(convert(float,case dbcr when 'C' then tran_amt else 0 end)) " & "From eff " & _
        "where acc_code = '" & mField_8c & "'" & "  and convert(varchar,vchdate,112) >= '" & _
        Format(gSeries, "yyyymmdd") & "' " & "  and convert(varchar,vchdate,112) <= '" & _
        Format(vVar_f4, "yyyymmdd") & "' " & "GROUP BY eff.Acc_Code, month(eff.vchdate) ")
    Set mField_48 = New ADODB.Recordset
    MsgBox "No Data For Display", 64, "Message"
    mField_70 = "select * from trantype"
    Call OpenRecordset(mField_44, "select * from trantype")
    Call Proc_00707580()
    mField_88 = 0x3ff00000
    Do
        Do
            sVar_34 = " "
        Loop
        Set mField_48 = New ADODB.Recordset
        If mRsCheck <> 0 Then
            Call Proc_00707660()
        Else
            If -1 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            Set mField_48 = New ADODB.Recordset
            Call Proc_00707660()
        End If
    Loop
    Call Proc_00707580()
End Sub
