VERSION 5.00
Begin VB.Form frmCfe
   Caption         =   "frmCfe"
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.TextBox txt_310
   End
End
Attribute VB_Name = "frmCfe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmCfe (Forms/Transactions_Banking_JV_Cash/frmCfe.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 19)
' =============================================================================

Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00e969a0()
    Dim sVar_18 As String
    If gCon < 0 Then
        gCon.RollbackTrans
    End If
    sVar_18 = "00000000001"
    Call Proc_00706fc0()
    mField_4c = 65535
End Sub

Private Sub Proc_00e96c60()
    Dim sVar_18 As String
    sVar_18 = "00011000001"
    Call Proc_00706fc0()
    gCon.BeginTrans
    txt_310.Text = "N"
End Sub

Private Sub QueryData_e96e10()
    Dim vVar_34 As Variant
    Dim vVar_38 As Variant
    Dim vVar_3c As Variant
    mRs.MoveFirst
    mRs.Find "name = '" & ctl_328.Value & "'"
    If mRs.EOF Then
        MsgBox "Account Name Not Found In Master", 64, "Message"
    Else
        txt_310.Text = "N"
        Do
            If Me <= Me Then
                If ctl_320.Value <> "Y" Then
                    mSql = "'" & ctl_320.Value & "'"
                End If
            End If
        Loop
    End If
    mSql = Trim("'" & ctl_320.Value & "'")
    If Len(Trim("'" & ctl_320.Value & "'")) > 2 Then
        mSql = Left(Trim("'" & ctl_320.Value & "'"), Len(Trim("'" & ctl_320.Value & "'")))
    End If
    If Left(Trim("'" & ctl_320.Value & "'"), Len(Trim("'" & ctl_320.Value & "'"))) = "" Then
        mField_48 = "select a.bt,c.shortname,a.vchno,a.vchdate,b.name,a.tran_amt,a.cform_no,a.cform_date,a.acc_code,a.id_no,a.taxcode,a.refno,a.refdate " & _
            "from inf a, accmst b, trantype c " & "where a.acc_code = '" & ctl_328.Value & "' " & _
            "  and a.acc_code = b.acc_code " & "  and format(a.vchdate,'yyyymmdd') between '" & _
            Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
            "  and (a.bt = 'PU' or a.bt = 'SL' or a.bt = 'DN' or a.bt = 'CN') " & _
            "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & _
            "order by format(a.vchdate,'yyyymmdd'),a.vchno,a.bt"
    Else
        mField_48 = vVar_34.Value & "' " & "  and a.acc_code = b.acc_code " & _
            "  and format(a.vchdate,'yyyymmdd') between '" & Format(vVar_38.Value, "yyyymmdd") & "' and '" & _
            Format(vVar_3c.Value, "yyyymmdd") & "' " & _
            "  and (a.bt = 'PU' or a.bt = 'SL' or a.bt = 'DN' or a.bt = 'CN') " & _
            "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.taxcode in (" & _
            Left(Trim("'" & ctl_320.Value & "'"), Len(Trim("'" & ctl_320.Value & "'"))) & ") " & _
            "order by format(a.vchdate,'yyyymmdd'),a.vchno,a.bt"
    End If
    Call OpenRecordset(mRsCheck, vVar_34.Value & "' " & "  and a.acc_code = b.acc_code " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(vVar_38.Value, "yyyymmdd") & "' and '" & _
        Format(vVar_3c.Value, "yyyymmdd") & "' " & _
        "  and (a.bt = 'PU' or a.bt = 'SL' or a.bt = 'DN' or a.bt = 'CN') " & _
        "  and a.tran_type = c.tran_type " & "  and a.bt = c.bt " & "  and a.taxcode in (" & Left(Trim("'" & _
        ctl_320.Value & "'"), Len(Trim("'" & ctl_320.Value & "'"))) & ") " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno,a.bt")
End Sub

Private Sub Proc_00e97d10(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_18 As String
    If pArg2 = 4 Then
        Call Proc_007074d0()
        gCon.RollbackTrans
        sVar_18 = "00000000001"
        Call Proc_00706fc0()
        Call Proc_007074d0()
        gCon.CommitTrans
        sVar_18 = "00000000001"
        Call Proc_00706fc0()
        mField_4c = 65535
    End If
End Sub

Private Sub PrintReport_e980a0()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    mField_48 = "Select * from accmst " & _
        "where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') " & _
        "order by name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from accmst " & _
        "where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_328.ReportFileName = "acc_code"
    mField_48 = "select * from taxcode order by name"
    Call OpenRecordset(mField_44, "select * from taxcode order by name")
    ctl_320.WindowTitle = 0
    ctl_320.Value = 800
    ctl_320.Value = 2600
    ctl_320.Value = 0
    Do
        If Not mField_44.EOF Then
            ctl_320.WindowTitle = ctl_320.WindowTitle
            ctl_320.Value = mField_44!taxcode
            ctl_320.Value = mField_44!Name
            mField_44.MoveNext
        End If
    Loop
    sVar_18 = "00000000001"
    Call Proc_00706fc0()
    mField_4c = 65535
End Sub

Private Sub Proc_00e98b60()
    ctl_324.WindowTitle = 1
    ctl_324.Value = 0x4f783c
    ctl_324.Value = "TYPE"
    ctl_324.Value = "Vch. No"
    ctl_324.Value = "Vch. Date"
    ctl_324.Value = "Party Name"
    ctl_324.Value = "Amount"
    ctl_324.Value = "C-Form No"
    ctl_324.Value = "C-Form Date"
    ctl_324.Value = "Acc Code"
    ctl_324.Value = "Id No"
    ctl_324.Value = "Tax Code"
    ctl_324.Value = "Ref. No"
    ctl_324.Value = "Ref. Date"
    ctl_324.Value = 600
    ctl_324.Value = 800
    ctl_324.Value = 1000
    ctl_324.Value = 0
    ctl_324.Value = 1200
    ctl_324.Value = 0
    ctl_324.Value = 1200
    Do
        If Not mRsCheck.EOF Then
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = mRsCheck!bt
            ctl_324.Value = mRsCheck!ShortName
            ctl_324.Value = mRsCheck!VchNo
            ctl_324.Value = mRsCheck!vchdate
            ctl_324.Value = mRsCheck!Name
            ctl_324.Value = mRsCheck!tran_amt
            ctl_324.Value = mRsCheck!cform_no
            ctl_324.Value = mRsCheck!cform_date
            ctl_324.Value = mRsCheck!acc_code
            ctl_324.Value = mRsCheck!id_no
            ctl_324.Value = mRsCheck!taxcode
            If "" <> Trim(mRsCheck!refno) Then
                ctl_324.Value = mRsCheck!refno
                ctl_324.Value = mRsCheck!refdate
            End If
            mRsCheck.MoveNext
        End If
    Loop
End Sub

Private Sub QueryData_e9b830()
    Dim vVar_88 As Variant
    Do
        If 1 <= 0 Then
            If ctl_324.Value <> ctl_324.Value Then
                ctl_324.Value = cbo_304.Text
                ctl_324.Value = cbo_308.Text
                If "" = Trim(ctl_324.Value) Then
                    Me = "update inf " & "set cform_no = '" & ctl_324.Value & "', cform_date = null " & _
                        "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' "
                Else
                    Call Proc_00706420()
                    Me = vVar_88 & "update inf " & "set cform_no = '" & ctl_324.Value & "', cform_date = '" & _
                        "'" & "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & _
                        "' "
                End If
                gCon.Execute vVar_88 & "update inf " & "set cform_no = '" & ctl_324.Value & _
                    "', cform_date = '" & "'" & "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & _
                    ctl_324.Value & "' "
            End If
        End If
    Loop
End Sub

Private Sub QueryData_e9cb60()
    Dim vVar_8c As Variant
    Do
        If 1 <= Me Then
            If ctl_324.Value <> ctl_324.Value Then
                ctl_324.Value = cbo_304.Text
                ctl_324.Value = cbo_308.Text
                If "" = Trim(ctl_324.Value) Then
                    mField_48 = "update inf " & "set cform_no = '" & ctl_324.Value & "', cform_date = null " & _
                        "where bt = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' "
                Else
                    Call Proc_00706420()
                    mField_48 = vVar_8c & vVar_8c & "'" & "where bt = '" & ctl_324.Value & "' " & _
                        "  and id_no = '" & ctl_324.Value & "' "
                End If
                gCon.Execute 0
            End If
        End If
    Loop
    txt_310.Text = "N"
End Sub
