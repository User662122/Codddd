VERSION 5.00
Begin VB.Form frmDesign
   Caption         =   "frmDesign"
   Begin VB.ComboBox cbo_designNo
   End
   Begin MSComCtl2.DTPicker dtp_304
   End
   Begin VB.ComboBox cbo_Repeat
   End
   Begin VB.ComboBox cbo_designdocno
   End
   Begin VB.TextBox txt_SRNO
   End
   Begin VB.Label lbl_32c
   End
   Begin MSComCtl2.DTPicker dtp_330
   End
   Begin VB.ComboBox cbo_334
   End
   Begin VB.TextBox txt_338
   End
   Begin VB.TextBox txt_33c
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.TextBox txt_344
   End
   Begin VB.TextBox txt_uid
   End
   Begin VB.TextBox txt_370
   End
   Begin VB.TextBox txt_ColorNo
   End
   Begin VB.TextBox txt_378
   End
   Begin VB.TextBox txt_37c
   End
   Begin VB.TextBox txt_388
   End
   Begin VB.ComboBox cbo_38c
   End
   Begin VB.TextBox txt_Finish
   End
   Begin VB.TextBox txt_MillCode
   End
End
Attribute VB_Name = "frmDesign"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmDesign (Forms/Masters/frmDesign.frm)
' SQL/ADO Procs : 13 (Total Procedures in Binary: 23)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1f4 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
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
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b4f880()
    mRsCheck.MoveFirst
    cbo_designdocno.Text = cbo_38c.Value
End Sub

Private Sub Proc_00b4fb30()
    mRsCheck.MoveFirst
    cbo_designdocno.Text = cbo_38c.Value
End Sub

Private Sub QueryData_b500f0()
    If txt_MillCode.Value = "" Then
        mField_5c = "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.ProcessRate, ReceiptMst.Amt, ReceiptMst.Finish " & _
            "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & _
            "WHERE ReceiptMst.SuppCode = '" & txt_MillCode.Value & "' And ReceiptMst.RecFin = 'N'"
        mSql.Close
        Call OpenRecordsetCon(mSql, "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.ProcessRate, ReceiptMst.Amt, ReceiptMst.Finish " & _
            "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & _
            "WHERE ReceiptMst.SuppCode = '" & txt_MillCode.Value & "' And ReceiptMst.RecFin = 'N'", mRs)
    End If
End Sub

Private Sub AddRecord_b503e0()
    Dim vVar_2c As Variant
    Dim vVar_c8 As Variant
    If "" = Trim(cbo_designdocno) Then
        MsgBox "Issue Document No cannot be blank", 64, "Save Message"
        cbo_designdocno.AddItem vVar_c8
    End If
    If "" = Trim(cbo_designNo.Text) Then
        MsgBox "Design No cannot be blank", 64, "Save Message"
    End If
    If dtp_304.Value <> "" Then
        MsgBox "Please specify the type.", 64, "Save Message"
    End If
    If vVar_2c.Value <> "" Then
        MsgBox "Supplier cannot be blank", 64, "Save Message"
    End If
    txt_Finish.Value = 8
    Do
        If 1 <= 4 Then
            mField_48.AddNew
            mField_48!uid = mField_64
            mField_48!designdocno = cbo_designdocno
            mField_48!LineNo = vVar_2c.Value
            mField_48!SRNO = vVar_2c.Value
            mField_48!RecMeter = vVar_2c.Value
            mField_48!Type = UCase(Left(dtp_304.Value, 1))
            mField_48!ColorNo = vVar_2c.Value
            mField_48.Update
        End If
    Loop
    vVar_2c.Text = CStr(0)
    Do
        If 1 <= 4 Then
            txt_ColorNo.Text = CStr(Val(vVar_2c.Text))
            txt_378.Text = CStr(Val(vVar_2c.Text))
            txt_37c.Text = CStr(Val(vVar_2c.Text))
            txt_370.Text = CStr(Val(vVar_2c.Text))
        End If
    Loop
End Sub

Private Sub Proc_00b52b10(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg2 = 4 Then
        Call Proc_007074d0()
    End If
    mRsAux.MoveFirst
End Sub

Private Sub PrintReport_b530a0()
    Dim sVar_18 As String
    Call Proc_00703b80()
    Call OpenConnection()
    mField_5c = "select * from control"
    Call OpenRecordsetCon(mRsAux, "select * from control", mRs)
    mField_5c = "select * from DesignMst order by DesignDocNo"
    Call OpenRecordsetCon(mRsCheck, "select * from DesignMst order by DesignDocNo", mRs)
    mField_5c = "select * from DesignMst order by DesignDocNo"
    Call OpenRecordsetCon(mRsTemp, "select * from DesignMst order by DesignDocNo", mRs)
    mField_5c = "select * from DesignDet order by DesignDocNo"
    Call OpenRecordsetCon(mField_44, "select * from DesignDet order by DesignDocNo", mRs)
    mField_5c = "select * from DesignTaka order by DesignDocNo"
    Call OpenRecordsetCon(mField_48, "select * from DesignTaka order by DesignDocNo", mRs)
    mField_5c = "select * from ReceiptMst"
    Call OpenRecordsetCon(mField_54, "select * from ReceiptMst", mRs)
    mField_5c = "select * from AccMst where (Acc_type = '02' or Acc_type = '52') order by Acc_Code"
    Call OpenRecordsetCon(mField_4c, "select * from AccMst where (Acc_type = '02' or Acc_type = '52') order by Acc_Code", mRs)
    txt_MillCode.ReportFileName = "Acc_Code"
    mField_5c = "select * from ReceiptMst where Finish = 'N' order by ReceiptDocNo"
    Call OpenRecordsetCon(mSql, "select * from ReceiptMst where Finish = 'N' order by ReceiptDocNo", mRs)
    mField_60 = "INQ."
    Call Proc_00705630()
    sVar_18 = "10000000001"
    Call Proc_00706fc0()
    Call Proc_00707b50()
End Sub

Private Sub Proc_00b53770()
    If mField_60 <> "INQ." Then
        MsgBox "Last Transaction Not Ended", 64, "Exit Message"
    Else
        mRs.Close
    End If
End Sub

Private Sub AddRecord_b538d0()
    mField_54.Close
    mField_54.Open "Select * from ReceiptMst Where ReceiptDocNo = '" & txt_uid.Text & _
        "'", mRs, adOpenKeyset, adLockOptimistic
    mRsCheck.AddNew
    mRsCheck!uid = mField_64
    mRsCheck!designdocno = cbo_designdocno.Text
    mRsCheck!designNo = cbo_designNo.Text
    mRsCheck!Type = UCase(Left(dtp_304.Value, 1))
    mRsCheck!Repeat = cbo_Repeat.Text
    mRsCheck!Date = ctl_394.Text
    mRsCheck!MillCode = txt_MillCode.Value
    mRsCheck!TotColors = Val(txt_37c.Text)
    mRsCheck!totMtr = Val(txt_370.Text)
    mRsCheck!finmtr = Val(txt_ColorNo.Text)
    mRsCheck!FoldMtr = Val(txt_378.Text)
    mRsCheck.Update
    Do
        If 1 <= 0 Then
            mField_44.AddNew
            mField_44!uid = mField_64
            mField_44!designdocno = CStr(Val(Trim(cbo_designdocno)))
            mField_44!LineNo = CStr(1)
            mField_44!designNo = txt_Finish.Value
            mField_44!lotno = txt_Finish.Value
            mField_44!finmtr = Val(txt_Finish.Value)
            mField_44!FoldMtr = Val(txt_Finish.Value)
            mField_44!Finish = Left(txt_Finish.Value, 1)
            mField_44!Meters = Val(txt_Finish.Value)
            mField_44!receiptno = txt_Finish.Value
            mField_44!Colors = Val(txt_Finish.Value)
            mField_44.Update
        End If
    Loop
    If 0x5262a8 = UCase(txt_Finish.Value) Then
        mField_54!RecFin = "Y"
    End If
    mField_5c = "select * from DesignDet order by DesignDocNo,LineNo"
    Call OpenRecordsetCon(0, "select * from DesignDet order by DesignDocNo,LineNo", mRs)
End Sub

Private Sub Proc_00b55310()
    Dim sSqlQuery As String
    Dim sVar_18 As String
    Call Proc_00705d30()
    sVar_18 = "10000000001"
    Call Proc_00706fc0()
    Call Proc_00707b50()
    sSqlQuery = "Select * from DesignDet where DesignDocNo = "
End Sub

Private Sub AddRecord_b55df0()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_60 = 0x4f52a8
    Call Proc_00705630()
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "DesignNo" & "'"
    If mRsAux.EOF Then
        mRsAux.AddNew
        mRsAux!prog_name = "DesignNo"
        mRsAux.Find "Prog_Name = '" & "DesignNo" & "'"
    End If
    cbo_designdocno.Text = (mRsAux!No_1 + 1)
    cbo_designNo.AddItem mRsAux
    mRs.BeginTrans
End Sub

Private Sub Proc_00b56600()
    mField_60 = "INQ."
    Call Proc_00705630()
    mRs.RollbackTrans
    Call Proc_0070dd40(ctl_384, 0)
End Sub

Private Sub SaveRecord_b567c0()
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(cbo_designdocno) Then
                MsgBox "Issue Document No cannot be blank", 64, "Save Message"
            Else
                If "" = Trim(cbo_designNo.Text) Then
                    MsgBox cbo_designNo.Text, 64, Trim(cbo_designNo.Text)
                Else
                    If dtp_304.Value <> "" Then
                        MsgBox cbo_designNo.Text, 64, Trim(cbo_designNo.Text)
                    Else
                        If txt_MillCode.Value <> "" Then
                            MsgBox txt_MillCode.Value, 64, Trim(cbo_designNo.Text)
                        Else
                            mField_5c = "select * from DesignMst where DesignDocNo = " & cbo_designdocno.Text
                            Call OpenRecordsetCon(mRsTemp, "select * from DesignMst where DesignDocNo = " & _
                                cbo_designdocno.Text, mRs)
                            mRsAux.Find "Prog_Name = '" & "DesignNo" & "'"
                            mRsAux!No_1 = (mRsAux!No_1 + 1)
                            mRsAux.Update
                            mField_60 = "INQ."
                            Call Proc_00705630()
                            mField_60 = "INQ."
                            mRsCheck.MoveLast
                            Call Proc_0070dd40(ctl_384, 0)
                            MsgBox mRsAux!No_1, 64, (mRsAux!No_1 + 1)
                            cbo_designdocno.AddItem 0xb5757d
                        End If
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00b575a0()
    mField_60 = "INQ."
    mRsCheck.MoveFirst
    mField_60 = "INQ."
    mRsCheck.MoveLast
End Sub

Public Sub setflexAdd_ColWidth()
    txt_Finish.Value = 900
End Sub
