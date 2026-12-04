VERSION 5.00
Begin VB.Form frmMill
   Caption         =   "frmMill"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.Label lbl_304
   End
   Begin MSFlexGridLib.MSFlexGrid msf_308
   End
   Begin VB.ComboBox cbo_MillFax
   End
   Begin VB.ComboBox cbo_MillCode
   End
   Begin VB.ComboBox cbo_millname
   End
   Begin VB.ComboBox cbo_MillAdd1
   End
   Begin VB.ComboBox cbo_MillAdd2
   End
   Begin VB.ComboBox cbo_MillAdd3
   End
   Begin VB.ComboBox cbo_MillCity
   End
   Begin VB.ComboBox cbo_MillCountry
   End
   Begin VB.ComboBox cbo_MillPhone1
   End
   Begin VB.ComboBox cbo_MillPhone2
   End
   Begin VB.ComboBox cbo_MillEmail
   End
   Begin VB.ComboBox cbo_348
   End
End
Attribute VB_Name = "frmMill"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMill (Forms/Masters/frmMill.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 22)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_1a4 As Variant
Private mField_1ec As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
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
Private mField_ac As Variant
Private mField_d8 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00909830()
    mRs.MoveFirst
    cbo_millname.Text = cbo_348.Value
End Sub

Private Sub Proc_00909ae0()
    mRs.MoveFirst
    cbo_millname.Text = cbo_348.Value
End Sub

Private Sub QueryData_909f50()
    Dim rs_30 As ADODB.Recordset
    Dim vVar_54 As Variant
    Do
        mSql = "select * from comploc " & "where companyno = " & vVar_54
        Set rs_30 = New ADODB.Recordset
        Do
            Call OpenConnection()
            mSql = "select * from control"
            Call OpenRecordsetCon(mField_4c, "select * from control", gConTarget)
            mSql = "select a.*,ucase(Millname) AS UNAME  from MillMst a order by MillCode"
            Call OpenRecordsetCon(rs_30, "select a.*,ucase(Millname) AS UNAME  from MillMst a order by MillCode", gConTarget)
        Loop
    Loop
End Sub

Private Sub QueryData_90c8b0()
    Dim rs_1c As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    mSql = "select * from company " & "order by companyno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from company " & "order by companyno", gConMain, adOpenDynamic, adLockOptimistic
    mSql = "select * from MillMst order by MillCode"
    Call OpenRecordset(mRs, "select * from MillMst order by MillCode")
    mField_54 = "INQ."
    If Not (mRs.RecordCount) Then
        mRs.MoveLast
    End If
    Call Proc_00705630()
    If Not mRs.EOF Then
        sVar_18 = "10000000001"
        Call Proc_00706b80()
    Else
        Call Proc_007076e0()
    End If
    mSql = "select * from Control"
    Call OpenRecordset(0, "select * from Control")
    rsTemp.MoveFirst
End Sub

Private Sub QueryData_90d230()
    If Not ("" = Trim(cbo_millname)) Then
        cbo_millname.Text = Trim(cbo_millname)
        If mField_54 = 0x4f52a8 Then
            mSql = "select * from MillMst " & "where MillName = '" & Trim(cbo_millname) & "' "
            Call OpenRecordset(mRsAux, "select * from MillMst " & "where MillName = '" & Trim(cbo_millname) & "' ")
            If mRsAux.EOF <> mRsAux Then
                MsgBox "Duplicate Mill Name Found In Master", 64, "Duplicate Entry"
            Else
            End If
            If mField_54 = "Edit" Then
                mSql = "select * from MillMst " & "where MillName = '" & Trim(cbo_millname) & "' " & _
                    "  and MillCode <> " & mRs!MillCode
                Call OpenRecordset(__vbaVarDup, "select * from MillMst " & "where MillName = '" & _
                    Trim(cbo_millname) & "' " & "  and MillCode <> " & mRs!MillCode)
                MsgBox "Mill Name Already Exist In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
End Sub

Private Sub SaveRecord_90daf0()
    gCon.BeginTrans
    mRs!MillCode = cbo_MillCode
    mRs!millname = cbo_millname.Text
    mRs!MillAdd1 = cbo_MillAdd1.Text
    mRs!MillAdd2 = cbo_MillAdd2.Text
    mRs!MillAdd3 = cbo_MillAdd3.Text
    mRs!MillCity = cbo_MillCity.Text
    mRs!MillCountry = cbo_MillCountry.Text
    mRs!MillPhone1 = cbo_MillPhone1.Text
    mRs!MillPhone2 = cbo_MillPhone2.Text
    mRs!MillFax = cbo_MillFax.Text
    mRs!MillEmail = cbo_MillEmail.Text
    mRs.Update
    gCon.CommitTrans
End Sub

Private Sub Proc_0090f170()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706b80()
    Call Proc_00705d30()
    mField_54 = 0x4f52a8
    Call Proc_00705630()
    mRsCheck.Find "Prog_Name = '" & "MillCode" & "'"
    cbo_MillCode.Text = (mRsCheck!No_1 + 1)
    cbo_millname.AddItem 0
End Sub

Private Sub AddRecord_90f970()
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_MillCode) Then
                MsgBox "Mill Code cannot be blank", 64, "Save Message"
                Do
                    If "" = Trim(cbo_millname) Then
                        MsgBox cbo_millname, 64, Trim(cbo_millname)
                    Else
                        If mField_54 = 0x4f52a8 Then
                            mSql = "select * from MillMst where MillCode = " & cbo_MillCode.Text
                            Call OpenRecordset(mRsAux, "select * from MillMst where MillCode = " & _
                                cbo_MillCode.Text)
                            If Not mRsAux.EOF Then
                                mSql = "select * from MillMst where MillName = '" & cbo_millname.Text & "'"
                                Call OpenRecordset(mRsAux, "select * from MillMst where MillName = '" & _
                                    cbo_millname.Text & "'")
                                mRs.AddNew
                                mRsCheck!No_1 = (mRsCheck!No_1 + 1)
                                mField_54 = "INQ."
                                mSql = "select * from MillMst " & "where MillName = '" & Trim(cbo_millname) & _
                                    "' " & "  and MillCode <> " & mRs!MillCode
                                Call OpenRecordset(mRsAux, "select * from MillMst " & "where MillName = '" & _
                                    Trim(cbo_millname) & "' " & "  and MillCode <> " & mRs!MillCode)
                                MsgBox cbo_millname, 64, Trim(cbo_millname)
                            End If
                        End If
                    End If
                Loop
            End If
        End If
        MsgBox cbo_millname, 64, Trim(cbo_millname)
        MsgBox "This Mill Name Already Exist In Master", 64, "Save Message"
        cbo_millname.AddItem cbo_MillCode
    End If
    Call Proc_00705630()
    mField_54 = "INQ."
End Sub

Private Sub Proc_00910c20()
    mField_54 = "INQ."
    mRs.MoveFirst
    mField_54 = "INQ."
    mRs.MoveLast
End Sub
