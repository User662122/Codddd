VERSION 5.00
Begin VB.Form frmTDS
   Caption         =   "frmTDS"
   Begin VB.TextBox txt_acc_code
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_324
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.TextBox txt_338
   End
End
Attribute VB_Name = "frmTDS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTDS (Forms/Reports_Registers_Stock_Tax/frmTDS.frm)
' SQL/ADO Procs : 17 (Total Procedures in Binary: 25)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00fc8070()
    Dim sVar_14 As String
    Dim vVar_ac As Variant
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    mField_64 = 0x4f52a8
    Call Proc_00705630()
    CrystalReport1.Value = vVar_ac
End Sub

Private Sub Proc_00fc88f0()
    mField_64 = "INQ."
    mField_44.MoveFirst
End Sub

Private Sub DeleteRecord_fc8b50()
    If Me = 0 Then
        MsgBox "Do You Want To Delete Whole Current TDS Certoficate " & ctl_30c.Text & Trim(ctl_30c.Text) & _
            "TDS No. :  " & mField_44!tds_no, 36, "Confirmation"
        If MsgBox "Do You Want To Delete Whole Current TDS Certoficate " & ctl_30c.Text & Trim(ctl_30c.Text) & "TDS No. :  " & mField_44!tds_no, 36, "Confirmation" = 7 Then
            mSql = "delete from tds " & "where tds_no = '" & mField_44!tds_no & "'"
        End If
    End If
    mField_64 = "INQ."
    mField_44.MoveLast
    mField_64 = "INQ."
End Sub

Private Sub PrintReport_fc9280()
    Dim vVar_1c As Variant
    Dim vVar_2c As Variant
    CrystalReport1.Value = vVar_2c
    CrystalReport1.ReportFileName = "acc_code"
    If mField_64 = 0x4f52a8 Then
        CrystalReport1.Value = vVar_1c
    End If
End Sub

Private Sub Proc_00fc9490()
    Dim vVar_40 As Variant
    If "" = Trim(CrystalReport1.Value) Then
    Else
        mRs.MoveFirst
        MsgBox "Account Name Not Found In Master", 64, "Message"
        CrystalReport1.Value = vVar_40
    End If
End Sub

Private Sub Proc_00fc98f0()
    If "" = Trim(ctl_33c.Value) Then
    Else
        mRsAux.MoveFirst
        MsgBox "Bank Name Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub Proc_00fc9e90()
    If "" = Trim(txt_338.Value) Then
    Else
        mField_4c.MoveFirst
        MsgBox "Nature Of Payment Not Found In Master", 64, "Message"
        txt_Name.Text = mField_4c!Name
    End If
End Sub

Private Sub QueryData_fca490()
    Dim vVar_4c As Variant
    mSql = "select * from TDS " & "where tds_no = '" & txt_acc_code.Text & "' " & _
        "order by format(cr_date,'yyyymmdd')"
    Call OpenRecordsetCon(mRsTemp, "select * from TDS " & "where tds_no = '" & txt_acc_code.Text & "' " & _
        "order by format(cr_date,'yyyymmdd')", gCon)
    If mRsTemp.RecordCount > 0 Then
        mRs.MoveFirst
        mRs.Find "acc_code = '" & mRsTemp!acc_code & "'"
        CrystalReport1.Value = vVar_4c
        ctl_32c.WindowTitle = 2
        Do
            If Not mRsTemp.EOF Then
                ctl_32c.WindowTitle = ctl_32c.WindowTitle
                mField_60 = ctl_32c
                ctl_32c.Value = mRsTemp!cr_date
                ctl_32c.Value = mRsTemp!cr_amt
                ctl_32c.Value = mRsTemp!tds_amt
                ctl_32c.Value = mRsTemp!tds_rate
                ctl_32c.Value = mRsTemp!challan_no
                ctl_32c.Value = mRsTemp!challan_date
                mRsAux.MoveFirst
                If Not mRsTemp.EOF Then
                    ctl_32c.Value = mRsTemp!Name
                End If
                ctl_32c.Value = mRsTemp!nat_of_pay
                mRsTemp.MoveNext
            End If
        Loop
    End If
    mRs.MoveFirst
    mRs.Find "acc_code = '" & mRsTemp!acc_code & "'"
    CrystalReport1.Value = vVar_4c
End Sub

Private Sub Proc_00fcb9c0()
    Dim vVar_64 As Variant
    If mField_54 = -1 Then
        ctl_32c.WindowTitle = ctl_32c.WindowTitle
        mField_60 = ctl_32c
    Else
    End If
    ctl_32c.Value = ctl_314.Text
    ctl_32c.Value = ctl_308.Text
    ctl_32c.Value = ctl_30c.Text
    ctl_32c.Value = ctl_310.Text
    ctl_32c.Value = ctl_31c.Text
    ctl_32c.Value = ctl_318.Text
    ctl_32c.Value = Left(mRsAux!grp_code, 7)
    ctl_32c.Value = mField_4c!nat_of_pay
    mField_54 = 65535
    CrystalReport1.Value = vVar_64
End Sub

Private Sub PrintReport_fcc470(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_28 As Variant
    Dim vVar_68 As Variant
    If "CBOACCHEAD" = UCase(New Object) Then
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            mRs.Requery
            CrystalReport1.Value = vVar_68
            CrystalReport1.ReportFileName = "acc_code"
            CrystalReport1.Value = vVar_28
        Else
            If pArg2 = 4 Then
                Call Proc_007074d0()
            End If
            If pArg2 = 2 Then
                Call Proc_007074d0()
            End If
        End If
    End If
End Sub

Private Sub AddRecord_fcd180()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_20 As Variant
    Dim vVar_54 As Variant
    Dim vVar_78 As Variant
    Call Proc_00703b80()
    gCanAdd = vVar_20
    gCanEdit = vVar_20
    gCanDelete = vVar_20
    mSql = "select * from control " & "where prog_name = 'TDS'"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from control " & "where prog_name = 'TDS'", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_20.RecordCount) Then
        rs_20.AddNew
        rs_20!prog_name = 0x544b08
        rs_20!Series = Format(gSeries, 0x4f1d88) & Format(vVar_54, 0x4f1d88)
        rs_20.Update
        rs_20.Requery
    End If
    mSql = "Select * from accmst " & "where acc_type = '03'  " & "order by name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from accmst " & "where acc_type = '03'  " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_33c.ReportFileName = "grp_code"
    mSql = "Select * from accmst " & _
        "where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') " & _
        "order by name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from accmst " & _
        "where (acc_type = '01' or acc_type = '02' or acc_type = '51' or acc_type = '52') " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    CrystalReport1.Value = vVar_78
    CrystalReport1.ReportFileName = "acc_code"
    mSql = "select * from tds_section order by nat_of_pay"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from tds_section order by nat_of_pay", gCon, adOpenDynamic, adLockOptimistic
    txt_338.ReportFileName = "name"
    mSql = "select * from tds " & "order by tds_no,format(cr_date,'yyyymmdd')"
    Call OpenRecordsetCon(mRsTemp, "select * from tds " & "order by tds_no,format(cr_date,'yyyymmdd')", gCon)
    mSql = "select distinct tds_no from tds "
    Call OpenRecordsetCon(mField_44, "select distinct tds_no from tds ", gCon)
    If Not (mField_44.RecordCount) Then
        mField_44.MoveLast
    End If
    mField_64 = "INQ."
    Call Proc_00705630()
    If Not mField_44.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_54 = 65535
End Sub

Private Sub Proc_00fce040()
    ctl_32c.WindowTitle = 2
    ctl_32c.Value = "Date Of "
    ctl_32c.Value = "Amount Paid "
    ctl_32c.Value = "Amt Of I-Tax "
    ctl_32c.Value = "Rate of "
    ctl_32c.Value = "Challan"
    ctl_32c.Value = "Challan "
    ctl_32c.Value = "Bank Name "
    ctl_32c.Value = "Nature"
    ctl_32c.Value = "Payment "
    ctl_32c.Value = "/Credited "
    ctl_32c.Value = "Deducted"
    ctl_32c.Value = "Which Deducted "
    ctl_32c.Value = 0x544d38
    ctl_32c.Value = "Date "
    ctl_32c.Value = "Of Tax Deducted"
    ctl_32c.Value = "Of Payment"
    ctl_32c.Value = 1200
    ctl_32c.Value = 2500
    ctl_32c.Value = 1200
End Sub

Private Sub Proc_00fce980()
    Dim vVar_30 As Variant
    MsgBox "Edit  =  YES" & vVar_30 & "DELETE = NO", 36, "Edit / Delete Selection"
    If MsgBox "Edit  =  YES" & vVar_30 & "DELETE = NO", 36, "Edit / Delete Selection" <> 6 Then
    Else
        Do
            If 8 <= vVar_30 Then
                Do
                    ctl_32c.Value = ctl_32c.Value
                Loop
            End If
        Loop
    End If
    ctl_32c.WindowTitle = ctl_32c.WindowTitle
    mField_60 = ctl_32c
End Sub

Private Sub QueryData_fcf8a0()
    Dim sVar_18 As String
    Dim vVar_3c As Variant
    If mField_44.RecordCount <= 0 Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        If mField_44.EOF Then
        Else
            If Not mField_44.BOF Then
                mSql = "select * from TDS " & "where tds_no = '" & mField_44!tds_no & "' " & _
                    "order by format(cr_date,'yyyymmdd')"
                Call OpenRecordsetCon(mRsTemp, "select * from TDS " & "where tds_no = '" & mField_44!tds_no & _
                    "' " & "order by format(cr_date,'yyyymmdd')", gCon)
                If Not (mField_44.RecordCount) Then
                    mRs.Find "acc_code = '" & mField_44!acc_code & "'"
                    CrystalReport1.Value = vVar_3c
                    ctl_32c.WindowTitle = 2
                    Do
                        If Not mRsTemp.EOF Then
                            ctl_32c.WindowTitle = ctl_32c.WindowTitle
                            ctl_32c.Value = mRsTemp!cr_date
                            ctl_32c.Value = mRsTemp!cr_amt
                            ctl_32c.Value = mRsTemp!tds_amt
                            ctl_32c.Value = mRsTemp!tds_rate
                            ctl_32c.Value = mRsTemp!challan_no
                            ctl_32c.Value = mRsTemp!challan_date
                            mRsAux.MoveFirst
                            If Not mRsTemp.EOF Then
                                ctl_32c.Value = mRsTemp!Name
                            End If
                            ctl_32c.Value = mRsTemp!nat_of_pay
                            mRsTemp.MoveNext
                        End If
                    Loop
                End If
            End If
            mRs.Find "acc_code = '" & mRsTemp!acc_code & "'"
            CrystalReport1.Value = vVar_3c
            Call Proc_00707b50()
        End If
    End If
End Sub

Private Sub Proc_00fd1120()
    Call Proc_00705d30()
    ctl_32c.WindowTitle = 2
End Sub

Private Sub DeleteRecord_fd11f0()
    Dim vVar_60 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    Else
    End If
    If "" = Trim(txt_acc_code.Text) Then
        MsgBox "TDS No. Required", 64, "Message"
        Do
            If "" = Trim(CrystalReport1.Value) Then
                MsgBox "Party Name Required", 64, "Message"
            End If
        Loop
    End If
    mRs.MoveFirst
    mRs.Find "name = '" & CrystalReport1.Value & "'"
    CrystalReport1.Value = vVar_60
    gCon.BeginTrans
    mSql = "delete from tds " & "where tds_no = '" & txt_acc_code.Text & "'"
    gCon.Execute "delete from tds " & "where tds_no = '" & txt_acc_code.Text & "'"
    mRsTemp.Requery
    Do
        mRsTemp.AddNew
        mRsTemp!tds_no = txt_acc_code.Text
        mRsTemp!acc_code = mRs!acc_code
        mRsTemp!cr_date = ctl_32c.Value
        mRsTemp!cr_amt = ctl_32c.Value
        mRsTemp!tds_amt = ctl_32c.Value
        mRsTemp!tds_rate = ctl_32c.Value
        mRsTemp!challan_no = ctl_32c.Value
        mRsTemp!challan_date = ctl_32c.Value
        mRsTemp!bank_code = Left(mRsAux!grp_code, 7)
        mRsTemp!nat_of_pay = ctl_32c.Value
        mRsTemp.Update
    Loop
    If mField_48!no_1 > Val(Right(txt_acc_code.Text, 6)) Then
        mField_48!no_1 = Val(Right(txt_acc_code.Text, 6))
    Else
    End If
    mRsTemp.Find "tds_no = '" & txt_acc_code.Text & "'"
    Call Proc_00705630()
    mField_54 = 65535
    Call Proc_0070dd40(ctl_2fc, 0)
End Sub

Private Sub QueryData_fd2be0()
    Dim vVar_4c As Variant
    If Not ("" = Trim(txt_acc_code.Text)) Then
        mSql = "select * from TDS " & "where tds_no = '" & txt_acc_code.Text & "' " & _
            "order by format(cr_date,'yyyymmdd')"
        Call OpenRecordsetCon(mRsTemp, "select * from TDS " & "where tds_no = '" & txt_acc_code.Text & "' " & _
            "order by format(cr_date,'yyyymmdd')", gCon)
        If mRsTemp.RecordCount > 0 Then
            mRs.MoveFirst
            mRs.Find "acc_code = '" & mRsTemp!acc_code & "'"
            CrystalReport1.Value = vVar_4c
            ctl_32c.WindowTitle = 2
            Do
                If Not mRsTemp.EOF Then
                    ctl_32c.WindowTitle = ctl_32c.WindowTitle
                    mField_60 = ctl_32c
                    ctl_32c.Value = mRsTemp!cr_date
                    ctl_32c.Value = mRsTemp!cr_amt
                    ctl_32c.Value = mRsTemp!tds_amt
                    ctl_32c.Value = mRsTemp!tds_rate
                    ctl_32c.Value = mRsTemp!challan_no
                    ctl_32c.Value = mRsTemp!challan_date
                    mRsAux.MoveFirst
                    If Not mRsTemp.EOF Then
                        ctl_32c.Value = mRsTemp!Name
                    End If
                    ctl_32c.Value = mRsTemp!nat_of_pay
                    mRsTemp.MoveNext
                End If
            Loop
        End If
        mRs.MoveFirst
        mRs.Find "acc_code = '" & mRsTemp!acc_code & "'"
        CrystalReport1.Value = vVar_4c
    End If
End Sub
