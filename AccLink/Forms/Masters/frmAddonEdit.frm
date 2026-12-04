VERSION 5.00
Begin VB.Form frmAddonEdit
   Caption         =   "frmAddonEdit"
   Begin MSComctlLib.ProgressBar prg_calc_on
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_acc_code
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid mshf_acc_code_sl
   End
End
Attribute VB_Name = "frmAddonEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAddonEdit (Forms/Masters/frmAddonEdit.frm)
' SQL/ADO Procs : 16 (Total Procedures in Binary: 33)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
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

Private Sub Proc_00942530()
    mRsAux.MoveFirst
End Sub

Private Sub Proc_00942880()
    mRsAux.MoveFirst
End Sub

Private Sub Proc_00943100()
    If "" = Trim(txt_acc_code.Value) Then
    Else
        mRsTemp.MoveFirst
        mRsTemp.Find "acc_code = '" & txt_acc_code.Value & "'"
        If mRsTemp.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_00943610()
    If "" = Trim(mshf_acc_code_sl.Value) Then
    Else
        mField_44.MoveFirst
        mField_44.Find "acc_code = '" & mshf_acc_code_sl.Value & "'"
        If mField_44.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
End Sub

Private Sub PrintReport_9439a0()
    Dim vVar_30 As Variant
    If gVar_1893248 <> 0 Then
        mField_54 = txt_acc_code.Value
        mRsTemp.Requery
        txt_acc_code.ReportFileName = "Acc_Code"
        mField_54 = mshf_acc_code_sl.Value
        mField_44.Requery
        mshf_acc_code_sl.Value = vVar_30
        mshf_acc_code_sl.ReportFileName = "Acc_Code"
        mshf_acc_code_sl.Value = vVar_30
    End If
End Sub

Private Sub PrintReport_943db0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_3c As Variant
    Dim vVar_9c As Variant
    If "CBOPURACC" = UCase(New Object) Then
        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
            mField_54 = mshf_acc_code_sl.Value
            mRsTemp.Requery
            txt_acc_code.ReportFileName = "Acc_Code"
            mField_44.Requery
            mshf_acc_code_sl.Value = vVar_9c
            mshf_acc_code_sl.ReportFileName = "Acc_Code"
            mshf_acc_code_sl.Value = vVar_9c
        Else
            If "CBOSALACC" = UCase(0) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    mField_54 = txt_acc_code.Value
                    mRsTemp.Requery
                    txt_acc_code.ReportFileName = "Acc_Code"
                    mField_44.Requery
                    mshf_acc_code_sl.Value = vVar_9c
                    mshf_acc_code_sl.ReportFileName = "Acc_Code"
                    mshf_acc_code_sl.Value = vVar_3c
                Else
                    If pArg2 = 4 Then
                        Call Proc_007074d0()
                    End If
                    If pArg2 = 2 Then
                        Call Proc_007074d0()
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub PrintReport_945490()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_3c As Variant
    Dim vVar_4c As Variant
    Call Proc_00703b80()
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    mField_54 = "select * from Addons " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from Addons " & "order by name", gCon)
    mField_54 = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mRsTemp, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    txt_acc_code.ReportFileName = "Acc_Code"
    mField_54 = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_44, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    mshf_acc_code_sl.Value = vVar_4c
    mshf_acc_code_sl.ReportFileName = "Acc_Code"
    mshf_acc_code_sl.Value = vVar_3c
    mField_60 = "INQ."
    If Not (mRsAux.RecordCount) Then
        mRsAux.MoveLast
    End If
    mField_54 = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mSql, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    Call Proc_00705630()
    If Not mRsAux.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub QueryData_946110()
    If Not ("" = Trim(txt_Name.Text)) Then
        If mField_60 = 0x4f52a8 Then
            mField_54 = "select * from Addons " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
            Call OpenRecordsetCon(mRsCheck, "select * from Addons " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "'", gCon)
            If mRsCheck.EOF Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
        End If
        If mField_60 = "Edit" Then
            mField_54 = "select * from addons " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & _
                "  and addons <> " & mRsAux!addons
            Call OpenRecordsetCon(0, "select * from addons " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons, gCon)
            If rsTemp.EOF Then
                MsgBox "Addons Name Already Exist In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
End Sub

Private Sub Proc_009469d0()
    mRs.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
End Sub

Private Sub SaveRecord_946ec0()
    mRsAux!Name = txt_Name.Text
    mRsAux!acc_code = txt_acc_code.Value
    mRsAux!acc_code_sl = mshf_acc_code_sl.Value
    mRsAux!calc_on = 0x511104
    mRsAux.Update
End Sub

Private Sub Proc_00947380()
    Dim sVar_28 As String
    Dim vVar_2c As Variant
    Dim vVar_60 As Variant
    Dim vVar_80 As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        mshf_acc_code_sl.Value = vVar_80
        mRsTemp.MoveFirst
        mRsTemp.Find "acc_code = '" & "'"
        mField_44.MoveFirst
        mField_44.Find "acc_code = '" & "'"
        If Not mField_44.EOF Then
            mshf_acc_code_sl.Value = vVar_60
        End If
        Call Proc_00707b50()
        If mRsAux.RecordCount <> 94 Then
        Else
            MsgBox CStr(mRsAux.RecordCount) & " :  " & vVar_2c, 48, "Error.."
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAddonEdit", "Proc_00947380", Err.Number, Err.Description)
End Sub

Private Sub QueryData_948cd0()
    Dim sVar_14 As String
    Dim vVar_a8 As Variant
    If Not ("" = Trim(txt_Name.Text)) Then
        mField_54 = "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & _
            "   or acc_code = '" & mRsAux!acc_code_sl & "' "
        Call OpenRecordsetCon(mField_48, "select * from eff " & "where acc_code = '" & mRsAux!acc_code & _
            "' " & "   or acc_code = '" & mRsAux!acc_code_sl & "' ", gCon)
        If mField_48.RecordCount > 0 Then
            MsgBox "Addons Ledger Entry Exist, You Can't Edit Addons", 64, "Message"
            MsgBox "Do You Want To Edit ? ", 36, "Confirmation"
            If MsgBox "Do You Want To Edit ? ", 36, "Confirmation" = 7 Then
                mField_5c = 65535
                sVar_14 = "00011000001"
                Call Proc_00706fc0()
                mField_60 = "Edit"
                mshf_acc_code_sl.Value = vVar_a8
                Call Proc_00705630()
            End If
        End If
    End If
End Sub

Private Sub QueryData_9493c0()
    Dim vVar_98 As Variant
    If Not ("" = Trim(txt_Name.Text)) Then
        mField_54 = "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & _
            "   or acc_code = '" & mRsAux!acc_code_sl & "' "
        Call OpenRecordsetCon(mField_48, "select * from eff " & "where acc_code = '" & mRsAux!acc_code & _
            "' " & "   or acc_code = '" & mRsAux!acc_code_sl & "' ", gCon)
        If Not (mField_48.RecordCount) Then
            MsgBox "Addons Ledger Entry Exist, You Can't Delete Addons", 64, "Message"
        Else
            MsgBox "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & _
                "   or acc_code = '" & mRsAux!acc_code_sl, vVar_98, "select * from eff " & _
                "where acc_code = '" & mRsAux!acc_code & "' " & "   or acc_code = '" & mRsAux!acc_code_sl
            If MsgBox "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & "   or acc_code = '" & mRsAux!acc_code_sl, vVar_98, "select * from eff " & "where acc_code = '" & mRsAux!acc_code & "' " & "   or acc_code = '" & mRsAux!acc_code_sl = 7 Then
                Call Proc_00705d30()
                mField_60 = "INQ."
            End If
        End If
    End If
End Sub

Private Sub AddRecord_949da0()
    Dim sVar_14 As String
    Dim vVar_c8 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            mRsTemp.MoveFirst
            MsgBox "Invalid Account for purchase", 64, "Invalid Account"
            Do
                Do
                    If "Y" = txt_acc_code!grp_flag Then
                        MsgBox "Purchase account defined as a group", 64, "Restriction"
                    End If
                Loop
                mField_44.MoveFirst
                mField_44.Find "acc_code = '" & mshf_acc_code_sl.Value & "'"
                If mField_44.EOF Then
                    MsgBox "Invalid Account for sales ", 64, "Invalid Account"
                    Do
                        If "Y" = mField_44!grp_flag Then
                            MsgBox "Sales account defined as a group", 64, "Restriction"
                        End If
                    Loop
                End If
                If mField_60 = 0x4f52a8 Then
                    mField_54 = "select * from addons " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
                    Call OpenRecordsetCon(mRsCheck, "select * from addons " & "where ucase(name) = '" & _
                        UCase(txt_Name.Text) & "'", gCon)
                    If mField_44.EOF = mRsCheck Then
                        mRsAux.AddNew
                        mRsAux!addons = mField_58
                        mRs!no_1 = Val(mField_58)
                        mRs.Update
                        sVar_14 = mField_60
                        mField_60 = "INQ."
                        If "INQ." = "Edit" Then
                            mField_54 = "select * from addons " & "where ucase(name) = '" & _
                                UCase(txt_Name.Text) & "' " & "  and addons <> " & mRsAux!addons
                            Call OpenRecordsetCon(mRsCheck, "select * from addons " & _
                                "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & "  and addons <> " & _
                                mRsAux!addons, gCon)
                            gCon.BeginTrans
                            MsgBox "Please Run Updation After Complete This Entry For Proper Data Updation", 64, "Run UPDATION"
                            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
                        End If
                    End If
                End If
            Loop
            MsgBox "Addons Name Already Exist In Master", 64, "Duplicate Entry"
        End If
    End If
    Call Proc_00705630()
    mshf_acc_code_sl.Value = vVar_c8
    mField_60 = "INQ."
    gCon.CommitTrans
    Call Proc_0070dd40(txt_Name, 0)
End Sub

Private Sub Proc_0094b370()
    mField_60 = "INQ."
    mRsAux.MoveFirst
    mField_60 = "INQ."
    mRsAux.MoveLast
End Sub

Private Sub DeleteRecord_94b620()
    Dim rs_14 As ADODB.Recordset
    Dim rs_28 As ADODB.Recordset
    Dim rs_48 As ADODB.Recordset
    Dim rs_6c As ADODB.Recordset
    Dim sVar_4c As String
    Dim vVar_128 As Variant
    Dim vVar_98 As Variant
    mField_54 = "select * from pthl " & "where addons = " & vVar_98 & " " & _
        "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no"
    Call OpenRecordset(rs_28, "select * from pthl " & "where addons = " & vVar_98 & " " & _
        "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no")
    Do
        mField_54 = "select * from eff " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & _
            "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "  and acc_code = '" & vVar_128 & "' " & "  and naration = '" & vVar_98 & "' "
        Call OpenRecordset(mField_48, "select * from eff " & "where bt = '" & vVar_98 & "' " & _
            "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "  and acc_code = '" & vVar_128 & "' " & "  and naration = '" & vVar_98 & "' ")
        If 0x4f9a8c = vVar_98 Then
        Else
            sVar_4c = "C"
        End If
        mField_54 = "select * from inf " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & _
            "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no"
        Call OpenRecordset(0, "select * from inf " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & _
            "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no")
        mField_54 = "select sum(amount) from PTHL1 " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & _
            "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' "
        Call OpenRecordset(rs_6c, "select sum(amount) from PTHL1 " & "where bt = '" & vVar_98 & "' " & _
            "  and id_no = '" & "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' ")
        mField_54 = "select * from ptl " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & _
            "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no"
        Call OpenRecordset(rs_48, "select * from ptl " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & _
            "select * from pthl " & "where addons = " & vVar_98 & " " & _
            "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
            "order by bt,id_no")
        Do
            mField_54 = "delete from eff " & "where bt = '" & vVar_98 & "' " & "  and id_no = '" & _
                "select * from pthl " & "where addons = " & vVar_98 & " " & _
                "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
                "  and acc_code = '" & vVar_128 & "' "
        Loop
    Loop
    mField_54 = "select * from pthl " & "where bt = '" & "' " & "  and id_no = '" & "select * from pthl " & _
        "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & _
        "order by bt,id_no" & "' " & "order by bt,id_no"
    Call OpenRecordset(rs_14, "select * from pthl " & "where bt = '" & "' " & "  and id_no = '" & _
        "select * from pthl " & "where addons = " & vVar_98 & " " & _
        "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & "order by bt,id_no" & "' " & _
        "order by bt,id_no")
    Do
        mField_54 = "delete from eff " & "where bt = '" & "' " & "  and id_no = '" & "select * from pthl " & _
            "where addons = " & vVar_98 & " " & "  and (bt = 'PU' or bt = 'SL' or bt = 'CN' or bt = 'DN') " & _
            "order by bt,id_no" & "' " & "  and acc_code = '" & vVar_128 & "' "
    Loop
End Sub
