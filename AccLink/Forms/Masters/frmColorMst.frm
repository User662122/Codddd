VERSION 5.00
Begin VB.Form frmColorMst
   Caption         =   "frmColorMst"
   Begin VB.ComboBox cbo_Color_desc
   End
   Begin VB.ComboBox cbo_ColorNo
   End
   Begin VB.ComboBox cbo_30c
   End
End
Attribute VB_Name = "frmColorMst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmColorMst (Forms/Masters/frmColorMst.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 24)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00911730()
    On Error GoTo ErrHandler
    mRs.MoveFirst
    mRs.Find "Color_desc = '" & cbo_30c.Value & "'"
    If mRs.EOF Then
        MsgBox "Please Select Colour From List", 64, "Message"
    Else
        cbo_Color_desc.Text = cbo_30c.Value
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmColorMst", "Proc_00911730", Err.Number, Err.Description)
End Sub

Private Sub QueryData_912340()
    Dim sVar_20 As String
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mRsTemp = "select * from Control"
    Call OpenRecordsetCon(mRsCheck, "select * from Control", gCon)
    mRsTemp = "select * from ColorMst order by ColorNo"
    Call OpenRecordsetCon(mRs, "select * from ColorMst order by ColorNo", gCon)
    mField_44 = "INQ."
    If Not (mRs.RecordCount) Then
        mRs.MoveLast
    End If
    Call Proc_00705630()
    If Not mRs.EOF Then
        sVar_20 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mRsCheck.MoveFirst
    Exit Sub
ErrHandler:
    Call Error_Log("frmColorMst", "QueryData_912340", Err.Number, Err.Description)
End Sub

Private Sub QueryData_912c50()
    On Error GoTo ErrHandler
    If Not ("" = Trim(cbo_Color_desc)) Then
        cbo_Color_desc.Text = Trim(cbo_Color_desc)
        If mField_44 = 0x4f52a8 Then
            mRsTemp = "select * from ColorMst " & "where Color_desc = '" & Trim(cbo_Color_desc) & "' "
            Call OpenRecordsetCon(mRsAux, "select * from ColorMst " & "where Color_desc = '" & _
                Trim(cbo_Color_desc) & "' ", gCon)
            If mRsAux.EOF <> mRsAux Then
                MsgBox "Duplicate Colour Name Found In Master", 64, "Duplicate Entry"
            Else
            End If
            If mField_44 = "Edit" Then
                mRsTemp = "select * from ColorMst " & "where Color_desc = '" & Trim(cbo_Color_desc) & "' " & _
                    "  and ColorNo <> " & mRs!ColorNo
                Call OpenRecordsetCon(__vbaVarDup, "select * from ColorMst " & "where Color_desc = '" & _
                    Trim(cbo_Color_desc) & "' " & "  and ColorNo <> " & mRs!ColorNo, gCon)
                If ('IAT', '__vbaVarDup').EOF Then
                    MsgBox "Colour Name Already Exist In Master", 64, "Duplicate Entry"
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmColorMst", "QueryData_912c50", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_9136a0()
    mRs!ColorNo = cbo_ColorNo
    mRs!Color_desc = cbo_Color_desc.Text
    mRs.Update
    gCon.CommitTrans
End Sub

Private Sub Proc_009138f0()
    Dim sVar_24 As String
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If Not (mRs.RecordCount) Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        cbo_ColorNo.Text = mRs!ColorNo
        cbo_Color_desc.Text = mRs!Color_desc
        Call Proc_00707b50()
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmColorMst", "Proc_009138f0", Err.Number, Err.Description)
End Sub

Private Sub Proc_00913e50()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_44 = 0x4f52a8
    Call Proc_00705630()
    mRsCheck.MoveFirst
    mRsCheck.Find "Prog_Name = '" & "ColorNo" & "'"
    cbo_ColorNo.Text = (mRsCheck!No_1 + 1)
    cbo_Color_desc.AddItem 0
End Sub

Private Sub AddRecord_914890()
    Dim sVar_20 As String
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_ColorNo) Then
                MsgBox "Colour Code cannot be blank", 64, "Save Message"
                Do
                    If "" = Trim(cbo_Color_desc) Then
                        MsgBox cbo_Color_desc, 64, Trim(cbo_Color_desc)
                    Else
                        If mField_44 = 0x4f52a8 Then
                            mRsTemp = "select * from ColorMst where ColorNo = " & cbo_ColorNo.Text
                            Call OpenRecordsetCon(mRsAux, "select * from ColorMst where ColorNo = " & _
                                cbo_ColorNo.Text, gCon)
                            If Not mRsAux.EOF Then
                                mRsTemp = "select * from ColorMst where Color_desc = '" & cbo_Color_desc.Text & "'"
                                Call OpenRecordsetCon(mRsAux, "select * from ColorMst where Color_desc = '" & _
                                    cbo_Color_desc.Text & "'", gCon)
                                mRs.AddNew
                                mRsCheck!No_1 = (mRsCheck!No_1 + 1)
                                sVar_20 = mField_44
                                mField_44 = "INQ."
                                mRsTemp = "select * from ColorMst " & "where Color_desc = '" & _
                                    Trim(cbo_Color_desc) & "' " & "  and ColorNo <> " & mRs!ColorNo
                                Call OpenRecordsetCon(mRsAux, "select * from ColorMst " & _
                                    "where Color_desc = '" & Trim(cbo_Color_desc) & "' " & _
                                    "  and ColorNo <> " & mRs!ColorNo, gCon)
                                MsgBox "Duplicate Colour Name Found In Master", 64, "Save Message"
                            End If
                        End If
                    End If
                Loop
            End If
        End If
        MsgBox "Duplicate Agent Code Found In Master", 64, "Save Message"
        Call Proc_00705630()
        mField_44 = "INQ."
        mRs.MoveLast
        Call Proc_0070dd40(ctl_310, 0)
        If mField_44 = 0x4f52a8 Then
            If gVar_1893242 <> 0 Then
                MsgBox "This Colour Name Already Exist In Master", 64, "Save Message"
                cbo_Color_desc.AddItem 0x915add
            Else
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmColorMst", "AddRecord_914890", Err.Number, Err.Description)
End Sub

Private Sub Proc_00915b00()
    mField_44 = "INQ."
    mRs.MoveFirst
    mField_44 = "INQ."
    mRs.MoveLast
End Sub
