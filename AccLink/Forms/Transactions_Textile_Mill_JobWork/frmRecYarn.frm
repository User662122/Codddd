VERSION 5.00
Begin VB.Form frmRecYarn
   Caption         =   "frmRecYarn"
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_serialno
   End
   Begin VB.ComboBox cbo_recdocno
   End
   Begin VB.ComboBox cbo_314
   End
   Begin VB.Label lbl_318
   End
   Begin VB.ComboBox cbo_itemcode
   End
   Begin VB.ComboBox cbo_320
   End
   Begin VB.TextBox txt_324
   End
   Begin VB.TextBox txt_TotNetWgt
   End
   Begin VB.TextBox txt_TotTareWgt
   End
   Begin VB.TextBox txt_TotGrsWgt
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmRecYarn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRecYarn (Forms/Transactions_Textile_Mill_JobWork/frmRecYarn.frm)
' SQL/ADO Procs : 16 (Total Procedures in Binary: 36)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_2bc As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_62 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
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

Private Sub Proc_00ba38b0()
    If ctl_34c.Value = "" Then
        mRsAux.MoveFirst
    End If
End Sub

Private Sub Proc_00ba3b70()
    Dim vVar_70 As Variant
    If 1 <> 0 Then
        MsgBox "Gross Weight cannot be blank", 64, "Gross Message"
    Else
        If mField_62 = -1 Then
            CrystalReport1.Value = cbo_308.Text
            CrystalReport1.Value = Format(Val(cbo_304.Text), "######0.000")
            CrystalReport1.Value = Format(Val(cbo_300.Text), "######0.000")
            CrystalReport1.Value = Format(Val(cbo_320.Text), "######0.000")
            CrystalReport1.Value = CStr(Val(cbo_314.Text))
            CrystalReport1.Value = vVar_70
        Else
            CrystalReport1.WindowTitle = CrystalReport1.WindowTitle
            CrystalReport1.Value = cbo_308.Text
            CrystalReport1.Value = Format(Val(cbo_304.Text), "######0.000")
            CrystalReport1.Value = Format(Val(cbo_300.Text), "######0.000")
            CrystalReport1.Value = Format(Val(cbo_320.Text), "######0.000")
            CrystalReport1.Value = CStr(Val(cbo_314.Text))
        End If
        cbo_308.Text = ""
        cbo_304.Text = ""
        cbo_300.Text = ""
        cbo_320.Text = ""
        cbo_314.Text = ""
        cbo_308.AddItem CrystalReport1
    End If
End Sub

Private Sub PrintReport_ba5230()
    CrystalReport1.SelectionFormula = 4
    mField_60 = CrystalReport1
End Sub

Private Sub Proc_00ba54d0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg2 = 4 Then
        Call Proc_007074d0()
    End If
    mRs.MoveFirst
End Sub

Private Sub PrintReport_ba5a70()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_1c As String
    Dim vVar_3c As Variant
    Call Proc_00703b80()
    mField_4c = "select * from control"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from control", gCon, adOpenDynamic, adLockOptimistic
    mField_4c = "select * from RecMst order by recdocdate,serialno"
    Call OpenRecordset(mRsAux, "select * from RecMst order by recdocdate,serialno")
    mField_4c = "select * from RecDet order by RecDocNo,SrNo"
    Call OpenRecordset(mRsTemp, "select * from RecDet order by RecDocNo,SrNo")
    mField_4c = "select * from ColorMst order by ColorNo"
    Call OpenRecordset(mField_48, "select * from ColorMst order by ColorNo")
    ctl_35c.ReportFileName = "ColorNo"
    mField_4c = "select * from Item order by Name"
    Call OpenRecordset(mField_44, "select * from Item order by Name")
    ctl_360.ReportFileName = "ItemCode"
    mField_64 = "INQ."
    If Not (mRsAux.RecordCount) Then
        mRsAux.MoveLast
    End If
    CrystalReport1.WindowTitle = 1
    Call Proc_00705630()
    CrystalReport1.Value = vVar_3c
    If Not mRsAux.EOF Then
        sVar_1c = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
End Sub

Private Sub AddRecord_ba6670()
    gCon.BeginTrans
    mRsAux!uid = mField_68
    mRsAux!recdocno = cbo_recdocno.Text
    mRsAux!RecDocDate = ctl_354.Text
    mRsAux!serialno = CStr(Val(cbo_serialno.Text))
    mRsAux!itemcode = ctl_360.Value
    mRsAux!0x51c4dc = cbo_itemcode.Text
    mRsAux!ColorNo = ctl_35c.Value
    mRsAux!TotGrsWgt = CStr(Val(txt_TotGrsWgt.Text))
    mRsAux!TotTareWgt = CStr(Val(txt_TotTareWgt.Text))
    mRsAux!TotNetWgt = CStr(Val(txt_TotNetWgt.Text))
    mRsAux!totPcs = CStr(Val(txt_324.Text))
    mRsAux.Update
    gCon.Execute "Delete * from RecDet " & "where RecDocNo = " & cbo_recdocno.Text & " "
    Do
        mRsTemp.AddNew
        mRsTemp!uid = mField_68
        mRsTemp!recdocno = CStr(Val(Trim(cbo_recdocno)))
        mRsTemp!RecDocDate = ctl_354.Text
        mRsTemp!SRNO = mSql
        mRsTemp!lotno = CStr(Val(CrystalReport1.Value))
        mRsTemp!GrsWgt = CStr(Val(CrystalReport1.Value))
        mRsTemp!TareWgt = CStr(Val(CrystalReport1.Value))
        mRsTemp!NetWgt = CStr(Val(CrystalReport1.Value))
        mRsTemp!qty = CStr(Val(CrystalReport1.Value))
        mRsTemp.Update
    Loop
    gCon.CommitTrans
    mField_4c = "select * from RecDet order by RecDocNo,SrNo"
    Call OpenRecordset(0, "select * from RecDet order by RecDocNo,SrNo")
End Sub

Private Sub Proc_00ba7e30()
    Dim sVar_18 As String
    Dim vVar_8c As Variant
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_18 = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    cbo_recdocno.Text = mRsAux!recdocno
    cbo_serialno.Text = mRsAux!serialno
    cbo_itemcode.Text = mRsAux.Fields(0x51c4dc)
    txt_TotGrsWgt.Text = Format(mRsAux!TotGrsWgt, "######0.000")
    txt_TotTareWgt.Text = Format(mRsAux!TotTareWgt, "######0.000")
    txt_TotNetWgt.Text = Format(mRsAux!TotNetWgt, "######0.000")
    CrystalReport1.WindowTitle = 1
    Do
        If Not mRsTemp.EOF Then
            If txt_324!recdocno = mRsAux!totPcs Then
                CrystalReport1.WindowTitle = CrystalReport1.WindowTitle
                CrystalReport1.Value = mRsTemp!lotno
                CrystalReport1.Value = Format(mRsTemp!GrsWgt, "#####.000")
                CrystalReport1.Value = Format(mRsTemp!TareWgt, "#####.000")
                CrystalReport1.Value = Format(mRsTemp!NetWgt, "#####.000")
                CrystalReport1.Value = mRsTemp!qty
            End If
            mRsTemp.MoveNext
        End If
    Loop
    CrystalReport1.Value = vVar_8c
    Call Proc_00707b50()
End Sub

Private Sub Proc_00ba9c20()
    Dim sVar_14 As String
    Dim vVar_68 As Variant
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_64 = 0x4f52a8
    Call Proc_00705630()
    CrystalReport1.Value = vVar_68
    txt_TotGrsWgt.Text = ""
    txt_TotTareWgt.Text = ""
    txt_TotNetWgt.Text = ""
    txt_324.Text = ""
    mRs.MoveFirst
    mRs.Find "Prog_Name = '" & "RecDocNo" & "'"
    cbo_recdocno.Text = (mRs!No_1 + 1)
    cbo_recdocno.Text = Trim(cbo_recdocno)
    If Len(cbo_recdocno.Text) <> 9 Then
        cbo_recdocno.Text = cbo_recdocno & Trim(cbo_recdocno)
    End If
End Sub

Private Sub QueryData_baa410()
    Dim rs_14 As ADODB.Recordset
    Dim sVar_18 As String
    Dim vVar_6c As Variant
    mField_4c = "select * from Saldet where recdocno = " & CStr(Val(cbo_recdocno.Text))
    Call OpenRecordset(rs_14, "select * from Saldet where recdocno = " & CStr(Val(cbo_recdocno.Text)))
    If Not (rs_14.RecordCount) Then
        MsgBox "Cartoon Already Sold . . .", 0
    Else
        sVar_18 = "00011000001"
        Call Proc_00706fc0()
        mField_64 = "Edit"
        Call Proc_00705630()
        CrystalReport1.Value = vVar_6c
    End If
End Sub

Private Sub QueryData_baa7d0()
    Dim rs_14 As ADODB.Recordset
    Dim sSqlQuery As String
    mField_4c = "select * from Saldet where recdocno = " & CStr(Val(cbo_recdocno.Text))
    Call OpenRecordset(rs_14, "select * from Saldet where recdocno = " & CStr(Val(cbo_recdocno.Text)))
    If Not (rs_14.RecordCount) Then
        MsgBox "Cartoon Already Sold . . .", 0
    Else
        MsgBox "Do You Want To Delete Current Record", 36, "Delete Message"
        If MsgBox "Do You Want To Delete Current Record", 36, "Delete Message" = 7 Then
            gCon.BeginTrans
            Call Proc_00705d30()
            mField_64 = "INQ."
        End If
    End If
    sSqlQuery = "Delete * from RecDet "
    sSqlQuery = "where RecDocNo = "
End Sub

Private Sub Proc_00bab110()
    Dim vVar_1c As Variant
    mField_64 = "INQ."
    Call Proc_00705630()
    CrystalReport1.Value = vVar_1c
    Call Proc_0070dd40(ctl_350, 0)
End Sub

Private Sub SaveRecord_bab2a0()
    Dim vVar_74 As Variant
    Dim vVar_b4 As Variant
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_recdocno) Then
                MsgBox "Receipt Document No cannot be blank", 64, "Save Message"
                cbo_recdocno.AddItem vVar_b4
                Do
                    Do
                        If ctl_360.Value <> "" Then
                            MsgBox ctl_360.Value, 64, "Save Message"
                        Else
                            If ctl_35c.Value <> "" Then
                                MsgBox ctl_35c.Value, 64, "Save Message"
                            Else
                                If mField_64 = 0x4f52a8 Then
                                    mField_4c = "select * from RecMst where RecDocNo = " & cbo_recdocno.Text
                                    Call OpenRecordset(mRsCheck, "select * from RecMst where RecDocNo = " & _
                                        cbo_recdocno.Text)
                                    mRs.Find "Prog_Name = '" & "RecDocNo" & "'"
                                    mRs!No_1 = (mRs!No_1 + 1)
                                    mRs.Update
                                    mField_64 = "INQ."
                                End If
                                Call Proc_00705630()
                                CrystalReport1.Value = vVar_74
                                mField_64 = "INQ."
                                mRsAux.MoveLast
                                Call Proc_0070dd40(ctl_350, 0)
                                MsgBox mRs!No_1, 64, (mRs!No_1 + 1)
                            End If
                        End If
                    Loop
                Loop
            End If
        End If
    End If
End Sub

Private Sub Proc_00babf30()
    mField_64 = "INQ."
    mRsAux.MoveFirst
    mField_64 = "INQ."
    mRsAux.MoveLast
End Sub

Private Sub Proc_00bac380()
    mRsAux.MoveFirst
End Sub

Private Sub Proc_00bac730()
    If CrystalReport1.WindowTitle <> 2 Then
        CrystalReport1.WindowTitle = 1
    Else
    End If
End Sub

Private Sub Proc_00badbb0()
    CrystalReport1.WindowTitle = 1
End Sub
