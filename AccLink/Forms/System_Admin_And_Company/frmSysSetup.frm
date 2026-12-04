VERSION 5.00
Begin VB.Form frmSysSetup
   Caption         =   "frmSysSetup"
   Begin VB.CommandButton cmd_2fc
   End
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin MSComctlLib.ListView lvw_30c
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin VB.Label lbl_320
   End
   Begin VB.ComboBox cbo_324
   End
   Begin MSComctlLib.ProgressBar prg_328
   End
   Begin VB.TextBox txt_texttype
   End
   Begin VB.TextBox txt_330
   End
   Begin VB.CommandButton cmd_334
   End
   Begin VB.CommandButton cmd_338
   End
   Begin MSComctlLib.ProgressBar prg_33c
   End
   Begin VB.CommandButton cmd_350
   End
   Begin MSComCtl2.DTPicker dtp_354
   End
   Begin VB.Label lbl_358
   End
   Begin VB.ComboBox cbo_remcode
   End
   Begin VB.TextBox txt_360
   End
   Begin VB.TextBox txt_364
   End
   Begin MSComCtl2.DTPicker dtp_Name
   End
   Begin VB.TextBox txt_ShortName
   End
   Begin MSComCtl2.DTPicker dtp_77c
   End
End
Attribute VB_Name = "frmSysSetup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSysSetup (Forms/System_Admin_And_Company/frmSysSetup.frm)
' SQL/ADO Procs : 10 (Total Procedures in Binary: 34)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1a4 As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_62 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_6e As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_958e80 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_f8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00958fa0()
    If "" = Trim(ctl_378.Value) Then
    Else
        mField_48.MoveFirst
        mField_48.Find "acc_code = '" & ctl_378.Value & "'"
        If mField_48.EOF Then
            MsgBox "Invalid Account", 64, "Message"
        End If
    End If
End Sub

Private Sub QueryData_959a40()
    If "" <> Trim(cbo_remcode) Then
        MsgBox "Last User defined Field Not Save", 64, "Message"
    End If
    If mField_6c = 0 Then
        ctl_374.WindowTitle = ctl_374.WindowTitle
    Else
    End If
    ctl_374.Value = 0
    ctl_374.Value = CStr(0)
    ctl_374.Value = IIf(0, 3, IIf(0, 1, 2))
    ctl_374.Value = CStr(0)
    If mField_70 <> 0 Then
        If ctl_378.Value <> 0 Then
            ctl_374.Value = ctl_378.Value
        End If
    End If
    Do
        If ctl_37c.Value <> 2 Then
            If ctl_37c.Value <> "Y" Then
                mField_5c = Format(Val(ctl_37c.Value), "O") & "'"
            End If
        End If
    Loop
    mField_5c = Left(Format(Val(ctl_37c.Value), "O") & "'", Len(Format(Val(ctl_37c.Value), "O") & "'"))
    ctl_374.Value = Left(Format(Val(ctl_37c.Value), "O") & "'", Len(Format(Val(ctl_37c.Value), "O") & "'"))
    Do
        mField_5c = "select * from remmstp " & "where bt = '" & ctl_374.Value & "' " & "  and tran_type = '" & _
            Format(Val(ctl_37c.Value), "O") & "'" & "' "
        Call OpenRecordset(mRsTemp, "select * from remmstp " & "where bt = '" & ctl_374.Value & "' " & _
            "  and tran_type = '" & Format(Val(ctl_37c.Value), "O") & "'" & "' ")
    Loop
    Do
        mField_5c = "select * from remmstp " & "where bt = '" & ctl_374.Value & "' " & "  and tran_type = '" & _
            Format(Val(ctl_37c.Value), "O") & "'" & "' "
        Call OpenRecordset(mRsTemp, "select * from remmstp " & "where bt = '" & ctl_374.Value & "' " & _
            "  and tran_type = '" & Format(Val(ctl_37c.Value), "O") & "'" & "' ")
    Loop
    mField_5c = "select * from remmstp " & "where bt = '" & "select * from remmstp " & "where bt = '" & _
        ctl_374.Value & "' " & "  and tran_type = '" & Format(Val(ctl_37c.Value), "O") & "'" & "' " & "' " & _
        "  and tran_type = '" & "' "
    Call OpenRecordset(mRsTemp, "select * from remmstp " & "where bt = '" & "select * from remmstp " & _
        "where bt = '" & ctl_374.Value & "' " & "  and tran_type = '" & Format(Val(ctl_37c.Value), "O") & _
        "'" & "' " & "' " & "  and tran_type = '" & "' ")
End Sub

Private Sub AddRecord_966d70()
    Dim vVar_28 As Variant
    Dim vVar_d4 As Variant
    If mField_6e = 0 Then
        mField_62 = Me
        ctl_384.WindowTitle = ctl_384.WindowTitle
    Else
    End If
    ctl_384.Value = cbo_remcode.Text
    ctl_384.Value = txt_360.Text
    ctl_384.Value = txt_364.Text
    ctl_384.Value = Left(dtp_354.Value, 1)
    Do
        If ctl_384.Value <> "" Then
            If Not (mRsCheck.RecordCount) Then
                mRsCheck.MoveFirst
            End If
            mRsCheck.Find "remcode = '" & ctl_384.Value & "'"
            If Not mRsCheck.EOF Then
                mRsCheck!bt = "remcode = '" & ctl_384.Value & "'"
                mRsCheck!remcode = Format(39, "O")
                mRsCheck!ShortName = ctl_384.Value
                mRsCheck!tran_type = txt_texttype.Text
                mRsCheck!texttype = ctl_384.Value
                mRsCheck.Update
            End If
            ctl_384.Value = mRsCheck!remcode
            ctl_384.Value = mRsCheck!bt
        End If
    Loop
    Do
        mRsCheck.AddNew
        mRsCheck!bt = 0
        mRsCheck!remcode = Format(1, "O")
        mRsCheck!ShortName = ctl_384.Value
        mRsCheck!tran_type = txt_texttype.Text
        mRsCheck.Update
        ctl_384.Value = mRsCheck!remcode
        ctl_384.Value = mRsCheck!bt
    Loop
    cbo_remcode.Text = ""
    dtp_354.Value = vVar_28
    txt_360.Text = ""
    txt_364.Text = ""
    cbo_remcode.AddItem vVar_d4
End Sub

Private Sub AddRecord_969130()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from control order by prog_name", gCon, adOpenDynamic, adLockOptimistic
    rs_20.MoveFirst
    rs_20.Find "prog_name = 'IT-AC-IN'"
    If rs_20.EOF Then
        rs_20.AddNew
        rs_20!prog_name = "IT-AC-IN"
        rs_20!Series = 0x4f783c
        rs_20.Update
        rs_20.Requery
        rs_20.MoveFirst
        rs_20.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = rs_20!Series Then
        mField_70 = 65535
    Else
    End If
    mField_5c = "select * from addons order by disp_sr"
    Call OpenRecordsetCon(mField_58, "select * from addons order by disp_sr", gCon)
    mField_5c = "select * from accmst " & "where grp_flag <> 'Y' " & "order by name"
    Call OpenRecordsetCon(mField_48, "select * from accmst " & "where grp_flag <> 'Y' " & "order by name", gCon)
    ctl_378.ReportFileName = "Acc_Code"
    dtp_Name.Value = "select * from accmst " & "where grp_flag <> 'Y' "
    mField_74 = "INQ."
    sVar_18 = "01000000001"
    Call Proc_00706fc0()
End Sub

Private Sub SaveRecord_969b70()
    Dim vVar_138 As Variant
    Dim vVar_20 As Variant
    Dim vVar_a4 As Variant
    Dim vVar_e4 As Variant
    cbo_31c.Text = ctl_374.Value
    cbo_324.Text = ctl_374.Value
    cbo_318.Text = ctl_374.Value
    cbo_314.Text = ctl_374.Value
    cbo_310.Text = ctl_374.Value
    txt_texttype.Text = ctl_374.Value
    mField_6c = 65535
    mField_60 = ctl_374
    cbo_remcode.Text = ctl_384.Value
    txt_360.Text = ctl_384.Value
    txt_364.Text = ctl_384.Value
    dtp_354.Value = vVar_20
    If 0 = vVar_138 Then
        mField_5c = "select * from eff " & "where bt = '" & ctl_374.Value & "' " & "  and tran_type = '" & _
            ctl_374.Value & "' "
        Call OpenRecordset(mField_44, "select * from eff " & "where bt = '" & ctl_374.Value & "' " & _
            "  and tran_type = '" & ctl_374.Value & "' ")
        If Not (mField_44.RecordCount) Then
            Do
                MsgBox "Ledger Entry Found ..You Can''t Delete This Type", 64, "Message"
                mRs.MoveFirst
                mRs.Update
                mField_5c = "delete * from remmst " & "where bt = '" & vVar_a4 & "' " & _
                    "  and tran_type = '" & vVar_e4 & "' "
                gCon.Execute "delete * from remmst " & "where bt = '" & vVar_a4 & "' " & _
                    "  and tran_type = '" & vVar_e4 & "' "
                mField_5c = "delete * from remmstp " & "where bt = '" & vVar_a4 & "' " & _
                    "  and tran_type = '" & ctl_374 & "' "
                gCon.Execute "delete * from remmstp " & "where bt = '" & vVar_a4 & "' " & _
                    "  and tran_type = '" & ctl_374 & "' "
                Do
                    If 1 <= mRs Then
                        ctl_374.Value = ctl_374
                    End If
                Loop
                ctl_374.WindowTitle = 1
                mField_5c = "select * from infrem " & "where bt = '" & ctl_384.Value & "' " & _
                    "  and remcode = '" & ctl_384.Value & "' "
                Call OpenRecordset(mField_54, "select * from infrem " & "where bt = '" & ctl_384.Value & _
                    "' " & "  and remcode = '" & ctl_384.Value & "' ")
            Loop
            mRsCheck.MoveFirst
            mRsCheck.Update
            Do
                If 1 <= mRsCheck Then
                    ctl_384.Value = ctl_384.Value
                End If
            Loop
        End If
        ctl_384.WindowTitle = ctl_384.WindowTitle
    End If
End Sub

Private Sub Proc_0096fe50()
    Dim sVar_14 As String
    sVar_14 = "01000000001"
    Call Proc_00706fc0()
    mField_74 = "INQ."
    Call Proc_00705d30()
    Call Proc_00705630()
    gCon.RollbackTrans
End Sub

Private Sub Proc_009700f0()
    Dim sVar_14 As String
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" <> Trim(cbo_31c) Then
                MsgBox "First Complite Transaction For Book Type", 64, "Message"
            Else
                If "" <> Trim(cbo_remcode) Then
                    MsgBox "First Complite Transaction For FIELDS", 64, "Message"
                Else
                    sVar_14 = "01000000001"
                    Call Proc_00706fc0()
                    mField_74 = "INQ."
                    Call Proc_00705630()
                    gCon.CommitTrans
                End If
            End If
        End If
    End If
End Sub

Private Sub QueryData_970780()
    mField_5c = "select * from trantype " & "where bt = '" & "' " & "order by Name"
    Call OpenRecordset(mRs, "select * from trantype " & "where bt = '" & "' " & "order by Name")
    txt_330.Text = 0
    ctl_374.WindowTitle = 0
    ctl_374.Value = 2200
    ctl_374.Value = 1000
    ctl_374.Value = 0
    ctl_374.Value = 650
    ctl_374.Value = 600
    ctl_374.Value = 0
    ctl_374.Value = 2400
    ctl_374.Value = 0
    ctl_374.Value = 400
    ctl_374.Value = 0
    ctl_374.Value = 800
    ctl_374.Value = 900
    ctl_374.Value = 0
    ctl_374.Value = 1150
    mField_60 = 65535
    Do
        mField_60 = Me
        ctl_374.WindowTitle = ctl_374.WindowTitle
        ctl_374.Value = rsTemp!Name
        ctl_374.Value = rsTemp!no_1
        ctl_374.Value = rsTemp!bt
        ctl_374.Value = rsTemp!tran_type
        ctl_374.Value = rsTemp!ShortName
        ctl_374.Value = rsTemp!type_flag
        ctl_374.Value = rsTemp!addon_flag
        ctl_374.Value = rsTemp!dispAcc
        ctl_374.Value = rsTemp!paymod
        ctl_374.Value = CStr(Val(rsTemp!net_roundoff))
        ctl_374.Value = CStr(Val(rsTemp!line_roundoff))
        ctl_374.Value = rsTemp!line_addons
        ctl_374.Value = CStr(Val(rsTemp!line_addons_Disp))
        If mField_70 <> 0 Then
            mField_48.MoveFirst
            mField_48.Find "acc_code = '" & mRs!acc_code & "'"
            If Not mField_48.EOF Then
                ctl_374.Value = rsTemp!acc_code
                ctl_374.Value = mField_48!Name
            Else
            End If
        End If
        mRs.MoveNext
    Loop
End Sub

Private Sub QueryData_9733f0()
    cbo_318.Text = UCase(cbo_318)
    MsgBox "Duplicate Short Name ", 64, "Message"
    mField_5c = "select * from trantype " & "where bt <> '" & txt_330.Text & "' " & "  and shortname = '" & _
        cbo_318.Text & "'"
    Call OpenRecordset(8, "select * from trantype " & "where bt <> '" & txt_330.Text & "' " & _
        "  and shortname = '" & cbo_318.Text & "'")
    If Not (8.RecordCount) Then
        MsgBox "Duplicate Short Name => " & 8!Name, 64, "Message"
    End If
End Sub

Private Sub QueryData_973ca0()
    mField_5c = "select * from remmst " & "where bt = '" & "' " & "  and tran_type = '" & txt_texttype.Text & _
        "' " & "order by ShortName"
    Call OpenRecordset(mRsCheck, "select * from remmst " & "where bt = '" & "' " & "  and tran_type = '" & _
        txt_texttype.Text & "' " & "order by ShortName")
    ctl_384.WindowTitle = 0
    mField_62 = 65535
    ctl_384.Value = 4500
    ctl_384.Value = 0
    ctl_384.Value = 800
    mField_62 = 65535
    Do
        If Not mRsCheck.EOF Then
            ctl_384.WindowTitle = ctl_384.WindowTitle
            ctl_384.Value = mRsCheck!ShortName
            ctl_384.Value = mRsCheck!bt
            ctl_384.Value = mRsCheck!remcode
            ctl_384.Value = mRsCheck!tran_type
            ctl_384.Value = mRsCheck!texttype
            mRsCheck.MoveNext
        End If
    Loop
    mField_5c = "select * from remmstp " & "where bt = '" & "' " & "  and tran_type = '" & txt_texttype.Text & "' "
    Call OpenRecordset(mRsTemp, "select * from remmstp " & "where bt = '" & "' " & "  and tran_type = '" & _
        txt_texttype.Text & "' ")
    Do
        If Not mRsTemp.EOF Then
            mRsTemp.MoveNext
        End If
    Loop
    mField_5c = "select * from trantype " & "where bt = '" & "' " & "  and tran_type = '" & _
        txt_texttype.Text & "' "
    Call OpenRecordset(mRsAux, "select * from trantype " & "where bt = '" & "' " & "  and tran_type = '" & _
        txt_texttype.Text & "' ")
    If Not (mField_58.RecordCount) Then
        mField_58.MoveFirst
    End If
    ctl_37c.WindowTitle = 0
    ctl_37c.Value = 0
    ctl_37c.Value = 4000
    ctl_37c.Value = 0
    Do
        If Not mField_58.EOF Then
            ctl_37c.WindowTitle = ctl_37c.WindowTitle
            ctl_37c.Value = mField_58!addons
            ctl_37c.Value = mField_58!Name
            ctl_37c.Value = "N"
        End If
        ctl_37c.Value = "Y"
        mField_58.MoveNext
    Loop
End Sub
