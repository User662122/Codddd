VERSION 5.00
Begin VB.Form frmBankCash
   Caption         =   "frmBankCash"
   Begin VB.ComboBox cbo_2fc
   End
   Begin MSComCtl2.DTPicker dtp_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin MSComctlLib.ProgressBar prg_30c
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.TextBox txt_328
   End
   Begin VB.TextBox txt_32c
   End
   Begin VB.TextBox txt_acc_type
   End
   Begin VB.TextBox txt_334
   End
   Begin VB.TextBox txt_338
   End
   Begin VB.TextBox txt_33c
   End
   Begin VB.TextBox txt_cl_dbcr
   End
   Begin VB.TextBox txt_344
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_350
   End
   Begin VB.TextBox txt_acc_code2
   End
   Begin VB.ComboBox cbo_remcode
   End
End
Attribute VB_Name = "frmBankCash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBankCash (Forms/Transactions_Banking_JV_Cash/frmBankCash.frm)
' SQL/ADO Procs : 23 (Total Procedures in Binary: 46)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_76 As Variant
Private mField_78 As Variant
Private mField_7a As Variant
Private mField_7c As Variant
Private mField_7e As Variant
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
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_ec As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_751d50()
    Dim rs_28 As ADODB.Recordset
    If txt_acc_code2.WindowTitle <> 0 Then
        mField_6c = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and sys_flag <> 'Y' " & "  and (acc_type = '04') " & "order by name"
        Set rs_28 = New ADODB.Recordset
        rs_28.Open "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
            "  and sys_flag <> 'Y' " & "  and (acc_type = '04') " & _
            "order by name", mRs, adOpenDynamic, adLockOptimistic
    Else
    End If
    mField_6c = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "  and (acc_type = '03') " & "order by name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "  and (acc_type = '03') " & _
        "order by name", mRs, adOpenDynamic, adLockOptimistic
End Sub

Private Sub Proc_00752630()
    If "" <> Trim(ctl_358.Value) Then
        If txt_338 <> 0 Then
            cbo_304.Text = txt_338.Text
            If txt_33c.Text <> "Credit" Then
                If dtp_300 < 0 Then
                    dtp_300.Value = 0
                End If
            End If
        End If
        mField_4c.MoveFirst
        mField_4c.Find "name = '" & ctl_358.Value & "'"
        If mField_4c.EOF Then
            MsgBox "Account Not Found In Master", 64, "Restriction"
        Else
            txt_cl_dbcr.Text = Format(mField_4c!cl_bal, "##,##,##,##0.00") & _
                IIf("C" = mField_4c!cl_dbcr, " Debit", " Credit")
        End If
    End If
End Sub

Private Sub Proc_00752fb0()
    If Not ("" = Trim(ctl_358.Value)) Then
        mField_4c.MoveFirst
        MsgBox "Account Not Found In Master", 64, "Message"
        MsgBox "Group Account Not Allowed In JV", 0
        If 0x4f9d3c = "Group Account Not Allowed In JV" Then
            MsgBox "Cash A/c Not Allowed In Transfer", 0
        End If
    End If
End Sub

Private Sub Proc_00753850()
    If "" = Trim(dtp_300.Value) Then
        dtp_300.Value = 0
    End If
    If 0x4f9dc0 = mField_4c!acc_type Then
        If dtp_300.Value <> "Debit" Then
            Do
                MsgBox "Bank A/c Must be Credited", 0
            Loop
        End If
    End If
    If mField_74 = 1 Then
        If txt_acc_code2.Value <> "Debit" Then
        Else
            txt_acc_type.Text = CStr(Val(txt_acc_type.Text))
        End If
        txt_acc_code2.Value = ctl_358.Value
        txt_acc_code2.Value = cbo_2fc.Text
        txt_acc_code2.Value = cbo_304.Text
        txt_acc_code2.Value = dtp_300.Value
        txt_acc_code2.Value = mField_4c!acc_code
        Do
            If 39 <= txt_acc_code2 Then
                txt_acc_code2.Value = txt_acc_code2.Value
            End If
        Loop
    End If
    txt_acc_code2.WindowTitle = 1
    txt_acc_code2.WindowTitle = 0
    txt_acc_code2.Value = ctl_358.Value
    txt_acc_code2.Value = cbo_2fc.Text
    txt_acc_code2.Value = Format(Val(cbo_304.Text), "######0.00")
    txt_acc_code2.Value = dtp_300.Value
    txt_acc_code2.Value = mField_4c!acc_code
    If dtp_300.Value <> "Debit" Then
        txt_334.Text = CStr(Val(txt_334.Text))
    Else
        txt_acc_type.Text = CStr(Val(txt_acc_type.Text))
    End If
    txt_338.Text = Format(Val(txt_acc_type.Text), "######0.00")
    txt_338.Text = Format(Val(txt_334.Text), "######0.00")
    txt_33c.Text = "Debit"
    txt_338.Text = "0.00"
    txt_33c.Text = ""
    cbo_2fc.Text = ""
    cbo_304.Text = ""
End Sub

Private Sub Proc_00756920()
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
End Sub

Private Sub QueryData_756d40()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_38 As Variant
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
    mField_6c = vVar_38 & ctl_348!tran_type & "' " & "order by bt,tran_type,vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open vVar_38 & ctl_348!tran_type & "' " & _
        "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
    sSqlQuery = "Select * from inf "
    sSqlQuery = "where bt = 'CB' "
End Sub

Private Sub Proc_007574c0()
    If "" = Trim(ctl_34c) Then
    Else
        mField_54.Find "tran_type = '" & txt_32c!tran_type & "'"
        mField_54.Find "vchno = '" & ctl_34c.Value & "'"
        If mField_54.EOF = -1 Then
            MsgBox "Voucher Not Found", 64, "Message"
        Else
        End If
    End If
End Sub

Private Sub Proc_00757de0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg2 = 3 Then
        Call GetHelpNar()
    End If
    If 0x1893170 = txt_acc_code2 Then
        If txt_acc_code2 <> 0 Then
        Else
            If 0x1893150 = mshf_350 Then
                If "CBOACC" = UCase(0) Then
                    Call Proc_00708900()
                Else
                End If
            End If
            If "CBOACC" = UCase(mshf_350) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    Call Proc_00708900()
                    mSql.Requery
                    mField_4c.Requery
                    mRsAux.Requery
                End If
            End If
            If pArg2 = 4 Then
                Call Proc_007074d0()
            End If
            If pArg2 = 2 Then
                Call Proc_007074d0()
            End If
        End If
    End If
End Sub

Private Sub QueryData_758e80()
    Dim rs_28 As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    Call OpenConnection()
    mField_6c = "select * from control"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "select * from control", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from inf " & "where bt = 'CB' " & "order by bt,tran_type,vchno"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from inf " & "where bt = 'CB' " & _
        "order by bt,tran_type,vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from infrem " & "where bt = 'CB' " & "order by bt,tran_type,vchno,remcode"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from infrem " & "where bt = 'CB' " & _
        "order by bt,tran_type,vchno,remcode", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from eff " & "where bt = 'CB' " & "order by vchno"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from eff " & "where bt = 'CB' " & "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from effline " & "where bt = 'CB' " & "order by vchno"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from effline " & "where bt = 'CB' " & _
        "order by vchno", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from accbom " & "order by compon_code,parent_code", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from accmst " & "order by name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from accmst " & "order by name", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "  and (acc_type = '03' or acc_type = '04') " & "order by name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from accmst " & "where acc_code not in (select parent_code from accbom) " & _
        "  and sys_flag <> 'Y' " & "  and (acc_type = '03' or acc_type = '04') " & _
        "order by name", mRs, adOpenDynamic, adLockOptimistic
    mField_6c = "Select * from trantype " & "where BT = 'CB' " & "order by name"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open "Select * from trantype " & "where BT = 'CB' " & _
        "order by name", mRs, adOpenDynamic, adLockOptimistic
    If Not (rs_28.RecordCount) Then
        rs_28.MoveLast
    End If
    Call Proc_00705630()
    If Not rs_28.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_7a = 65535
    mField_84 = "INQ."
End Sub

Private Sub Proc_0075a000()
    txt_acc_code2.WindowTitle = 0
    txt_acc_code2.Value = txt_acc_code2
    txt_acc_code2.Value = 0
    mField_78 = 65535
End Sub

Private Sub Proc_0075a3b0()
    Dim vVar_28 As Variant
    Dim vVar_44 As Variant
    Dim vVar_e8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Last Transaction Not Saved" & vVar_44 & "Please First Save It", 64, "Save Last Transaction"
    mRs.Close
    MsgBox CStr(vVar_e8) & " :- " & vVar_28, 0
    Exit Sub
ErrHandler:
    Call Error_Log("frmBankCash", "Proc_0075a3b0", Err.Number, Err.Description)
End Sub

Private Sub Proc_0075a890()
    If mField_74 = 1 Then
    Else
        If mField_84 = 0x4f52a8 Then
            mField_74 = 1
            mField_76 = txt_acc_code2
            If Not ("" = Trim(txt_acc_code2.Value)) Then
                cbo_2fc.Text = txt_acc_code2.Value
                cbo_304.Text = txt_acc_code2.Value
                dtp_300.Value = 15
                mField_4c.MoveFirst
                mField_4c.Find "name = '" & ctl_358.Value & "'"
                If mField_4c.EOF = -1 Then
                    MsgBox "Please Not Save This Entry " & ctl_358.Value & _
                        "Contect System Developer", 64, "Message"
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_0075c570()
    Dim sVar_18 As String
    If Not ("" = Trim(cbo_314)) Then
        If mField_84 = "Edit" Then
            mField_54.Find "id_no = '" & cbo_314.Text & "'"
            If mField_54.EOF = -1 Then
                MsgBox "ID-No. Not Found", 64, "Message"
            Else
                sVar_18 = "00011000001"
                Call Proc_00706fc0()
                mField_84 = "Edit"
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Private Sub Proc_0075d4d0()
    If mField_84 = 0x4f52a8 Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        If Len(cbo_no_1.Text) <> 9 Then
            cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
        End If
    End If
End Sub

Private Sub Proc_0075dcb0()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_84 = 0x4f52a8
    Call Proc_00705630()
    sVar_14 = 0x4f66c0
    cbo_314.Text = GetSeries()
    txt_acc_type.Text = "0.00"
    txt_334.Text = "0.00"
    dtp_300.Value = mRsCheck
    mRs.BeginTrans
End Sub

Private Sub Proc_0075e0e0()
    Dim sVar_14 As String
    sVar_14 = "11100111111"
    Call Proc_00706fc0()
    mField_84 = "INQ."
    Call Proc_00705630()
    mRs.RollbackTrans
    mField_7a = 65535
    txt_338.Text = ""
    txt_33c.Text = ""
End Sub

Private Sub Proc_0075e340()
    Dim sVar_14 As String
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_84 = "Edit"
        Call Proc_00705630()
        mRs.BeginTrans
    End If
End Sub

Private Sub Proc_0075e7d0()
    mField_84 = "INQ."
    mField_54.MoveFirst
End Sub

Private Sub DeleteRecord_75eb60()
    Dim vVar_74 As Variant
    Dim vVar_a4 As Variant
    MsgBox "Do You Want To Delete Current Record " & cbo_no_1 & vVar_74 & "Voucher No. :  " & _
        vVar_a4, 36, "Confirmation"
    mField_6c = "delete from effline " & "where bt = '" & cbo_no_1 & "' " & "  and id_no = '" & vVar_a4 & _
        "' " & " "
    Do
        Do
            mField_80 = mField_4c
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
    Loop
    Call Proc_00707b50()
    mField_84 = "INQ."
    mField_54.MoveLast
    mField_84 = "INQ."
End Sub

Private Sub Proc_00761290()
    Dim rs_44 As ADODB.Recordset
    Dim sVar_1c As String
    Dim sVar_2c As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    Else
    End If
    MsgBox "DEBIT And CREDIT  Must be Equal For JV", 64, "Balance Not Equal"
    If "" = Trim(cbo_no_1) Then
        MsgBox "Voucher No. Required", 64, "Message"
        Do
            Do
                If "" = Trim(ctl_364.Value) Then
                    MsgBox "Transaction Type Required", 64, "Message"
                End If
                MsgBox "Zero amount Transaction . . . Can't save", 64, "Restriction"
                If mField_84 = 0x4f52a8 Then
                    mField_6c = "Select * from inf " & "where bt = 'CB' " & "  and vchno = '" & "' " & _
                        "  and tran_type = '" & "Zero amount Transaction . . . Can't save" & "' " & _
                        "order by bt,vchno"
                    Set rs_44 = New ADODB.Recordset
                    MsgBox "Voucher No. Already Exist" & "Zero amount Transaction . . . Can't save" & _
                        "Please Submit Another Voucher No ", 64, "Message"
                End If
            Loop
        Loop
    End If
    Do
        Do
            Do
                Call Proc_00707580()
                Call Proc_00707660()
            Loop
        Loop
    Loop
    mField_6c = "delete * from infrem " & "where bt = 'CB' " & "  and id_no = '" & _
        "Zero amount Transaction . . . Can't save" & "'"
    mField_6c = "delete * from effline " & "where bt = 'CB' " & "  and id_no = '" & "'"
    sVar_2c = "11100111111"
    Call Proc_00706fc0()
    sVar_1c = mField_84
    mField_84 = "INQ."
    Call Proc_00705630()
End Sub

Private Sub Proc_00763f40()
    Dim rs_20 As ADODB.Recordset
    Call Proc_00707b50()
    If mRsTemp < 0 Then
        MsgBox "Transection Type Not Define", 64, "Message"
    End If
    Do
        If ctl_364 <= ctl_364 Then
            cbo_remcode.Value = ""
        End If
    Loop
    Do
        If mField_58 <= mField_58 Then
            If cbo_remcode.Value = "id_no = '" & cbo_remcode.WindowTitle Then
                cbo_remcode.Value = cbo_remcode.Value
            End If
        End If
    Loop
    mField_6c = "select * from eff " & "where bt = 'CB' " & "  and id_no = '" & "' "
    Set rs_20 = New ADODB.Recordset
    Do
        mField_4c.Find "acc_code = '" & "'"
        txt_acc_code2.WindowTitle = txt_acc_code2
        txt_acc_code2.Value = mField_4c!Name
        txt_acc_code2.Value = rs_20!acc_code
        txt_acc_code2.Value = rs_20!Naration
        txt_acc_code2.Value = Format(rs_20!tran_amt, "######0.00")
        txt_acc_code2.Value = IIf("C" = rs_20!dbcr, "Debit", "Credit")
    Loop
    Call Proc_00707b50()
End Sub

Private Sub Proc_00767200()
    If "" <> Trim(cbo_310) Then
        cbo_remcode.Value = 0
    End If
    MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
    Do
        Do
            If "" <> Trim(cbo_remcode.Value) Then
                mField_58!remcode = cbo_remcode.Value
            End If
        Loop
        mField_60!acc_code = txt_acc_code2.Value
        mField_60!tran_amt = Val(txt_acc_code2.Value)
        mField_60!dbcr = Left(txt_acc_code2.Value, 1)
        mField_60!Naration = txt_acc_code2.Value
        If txt_acc_code2.WindowTitle <> 2 Then
            mField_60!acc_code2 = txt_acc_code2.Value
        End If
        mField_60!acc_code2 = "*From JV*"
        mField_4c.MoveFirst
        If 0x4f9dc0 = txt_acc_code2.Value Then
            mField_68!BankName = txt_acc_code2.Value
        End If
        Do
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
End Sub

Private Sub QueryData_76c0f0()
    cbo_remcode.WindowTitle = 0
    mField_6c = "select * from remmst " & "where bt = 'CB' " & "  and tran_type = '" & mRsTemp!tran_type & _
        "' " & "order by remcode"
    Call OpenRecordsetCon(mField_44, "select * from remmst " & "where bt = 'CB' " & "  and tran_type = '" & _
        mRsTemp!tran_type & "' " & "order by remcode", 0)
    Do
        If Not rsTemp.EOF Then
            cbo_remcode.WindowTitle = cbo_remcode.WindowTitle
            cbo_remcode.Value = mField_44!remcode
            cbo_remcode.Value = rsTemp!ShortName
            cbo_remcode.Value = 315
            mField_44.MoveNext
        End If
    Loop
    cbo_remcode.Value = 0
    cbo_remcode.Value = 1300
    cbo_remcode.Value = 3000
    mField_6c = "select * from remmstP " & "where bt = 'CB' " & "  and tran_type = '" & mRsTemp!tran_type & _
        "' " & "order by remcode"
    Call OpenRecordsetCon(mField_48, "select * from remmstP " & "where bt = 'CB' " & "  and tran_type = '" & _
        mRsTemp!tran_type & "' " & "order by remcode", mRs)
    Do
        If Not mField_48.EOF Then
            mField_48.MoveNext
        End If
    Loop
End Sub
