VERSION 5.00
Begin VB.Form frmSauda
   Caption         =   "frmSauda"
   Begin VB.ComboBox cbo_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_nooflot
   End
   Begin VB.ComboBox cbo_Rate
   End
   Begin VB.ComboBox cbo_SaudaNo
   End
   Begin VB.ComboBox cbo_SaudaDocNo
   End
   Begin VB.TextBox txt_SaudaDocDate
   End
   Begin VB.ComboBox cbo_344
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_350
   End
   Begin Crystal.CrystalReport CrystalReport_354
   End
End
Attribute VB_Name = "frmSauda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSauda (Forms/Transactions_Sales_Purchase_Orders/frmSauda.frm)
' SQL/ADO Procs : 16 (Total Procedures in Binary: 26)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1e8 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_8 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b24c50()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport1)) Then
        mRsTemp.MoveFirst
        MsgBox "Agent Master Not Found", 64, "Message"
        CrystalReport1.Value = vVar_40
    End If
End Sub

Private Sub Proc_00b25070()
    mRsAux.MoveFirst
    cbo_SaudaNo.Text = cbo_344.Value
End Sub

Private Sub Proc_00b25320()
    mRsAux.MoveFirst
    cbo_SaudaNo.Text = cbo_344.Value
End Sub

Private Sub Proc_00b25790()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_350)) Then
        mField_48.MoveFirst
        MsgBox "Item Master Not Found", 64, "Message"
        CrystalReport_350.Value = vVar_40
    End If
End Sub

Public Sub CboSupplier_Validate()
    Dim sVar_30 As String
    Dim vVar_40 As Variant
    Dim vVar_58 As Variant
    Dim vVar_68 As Variant
    Dim vVar_88 As Variant
    If "" = Trim(CrystalReport_354) Then
    Else
        mField_44.MoveFirst
        mField_44.Find "name = '" & CrystalReport_354.Value & "'"
        If mField_44.EOF Then
            MsgBox "Supplier Master Not Found", 64, "Message"
        Else
            CrystalReport_354.Value = vVar_58
            If mField_58 = 0x4f52a8 Then
                If mRsTemp.RecordCount > 0 Then
                    mRsTemp.MoveFirst
                    mRsTemp.Find "Agentcode = " & CStr(Val(vVar_40))
                    If Not mRsTemp.EOF Then
                        CrystalReport1.Value = vVar_68
                        CrystalReport1.Value = vVar_58
                    Else
                        CrystalReport1.Value = vVar_88
                    End If
                Else
                    MsgBox "Agent Master Not Define", 64, "Agent Data Require"
                End If
            End If
            sVar_30 = "CboSupplier_Validate"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Form_KeyDown(ByRef pArg1 As Variant)
    Dim sVar_30 As String
    Dim vVar_84 As Variant
    If 0x1893170 = pArg1 Then
        mRsTemp.Requery
        CrystalReport1.Value = vVar_84
        CrystalReport1.ReportFileName = "AgentCode"
        mField_44.Requery
        CrystalReport_354.Value = vVar_84
        CrystalReport_354.ReportFileName = "Acc_code"
        mField_48.Requery
        CrystalReport_350.Value = vVar_84
        CrystalReport_350.ReportFileName = "ItemCode"
    Else
        If Me = gVar_1893180 Then
            If "CBOAGENT" = UCase(App) Then
                MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Agent Master ?", 36, "Selection" <> 6 Then
                    mRsTemp.Requery
                    CrystalReport1.Value = vVar_84
                    CrystalReport1.ReportFileName = "Agentcode"
                Else
                    If "CBOSUPPLIER" = UCase(CrystalReport1) Then
                        MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                            mField_44.Requery
                            CrystalReport_354.Value = vVar_84
                            CrystalReport_354.ReportFileName = "Acc_code"
                            CrystalReport_354.Value = vVar_84
                        Else
                            MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                            mField_48.Requery
                            CrystalReport_350.Value = vVar_84
                            CrystalReport_350.ReportFileName = "ItemCode"
                            Call Proc_007074d0()
                            sVar_30 = "Form_KeyDown"
                        End If
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Form_Load()
    Dim rs_3c As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_64 As Variant
    Call Proc_00703b80()
    Call OpenConnection()
    Me = "select * from control"
    Call OpenRecordsetCon("select * from control", "select * from control", "select * from control")
    Me = "Select * from Sauda order by SaudaDocNo"
    Call OpenRecordsetCon("Select * from Sauda order by SaudaDocNo", "Select * from Sauda order by SaudaDocNo", "Select * from Sauda order by SaudaDocNo")
    Set rs_3c = New ADODB.Recordset
    mRsTemp.Open "Select * from AgentMst", rs_3c, 0x4f1b08, Me
    Me = "Select * from AccMst " & _
        "where (Acc_type = '02' or acc_type = '01' or Acc_type = '52' or acc_type = '51') " & _
        "  And Grp_flag = 'N' " & "order by name "
    Me = "Select * from AccMst " & "where (Acc_type = '02') " & "  And Grp_flag = 'N' " & "order by name "
    mField_44.Open mSql, 0x428cb6, adOpenDynamic, adLockOptimistic
    mField_48.Open "Select * from Item", -8, adOpenDynamic, adLockOptimistic
    CrystalReport1.Value = vVar_64
    CrystalReport1.ReportFileName = "AgentCode"
    CrystalReport_354.Value = vVar_64
    CrystalReport_354.ReportFileName = "Acc_code"
    CrystalReport_350.Value = vVar_64
    CrystalReport_350.ReportFileName = "ItemCode"
    Me = "INQ."
    If mRsAux.RecordCount > 0 Then
        mRsAux.MoveLast
    End If
    Call Proc_00705630()
    If mRsAux.BOF = -1 Then
        sVar_24 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    mField_4c.MoveFirst
    sVar_30 = "Form_Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_00b29fe0()
    If mField_58 <> "INQ." Then
        MsgBox "Last Transaction Not Ended", 64, "Exit Message"
    Else
        mRs.Close
    End If
End Sub

Private Sub SaveRecord_b2a140()
    mRs.BeginTrans
    mRsAux!uid = mField_5c
    mRsAux!SaudaDocNo = cbo_SaudaDocNo.Text
    mRsAux!SaudaNo = cbo_SaudaNo.Text
    mRsAux!SaudaDocDate = txt_SaudaDocDate.Text
    mRsAux!agentcode = CrystalReport1.Value
    mRsAux!SuppCode = CrystalReport_354.Value
    mRsAux!itemcode = CrystalReport_350.Value
    mRsAux!Rate = cbo_Rate.Text
    mRsAux!nooflot = cbo_nooflot.Text
    mRsAux!0x524764 = cbo_300.Text
    mRsAux!0x4f899c = cbo_2fc.Text
    mRsAux.Update
    mRs.CommitTrans
End Sub

Public Sub Data_Assign()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_6c As Variant
    Call Proc_00705d30()
    If mRsAux.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    cbo_SaudaDocNo.Text = ""
    cbo_SaudaNo.Text = ""
    mRsTemp.MoveFirst
    mRsTemp.Find "AgentCode = '" & "'"
    CrystalReport1.Value = vVar_6c
    mField_44.MoveFirst
    mField_44.Find "Acc_Code = '" & "'"
    CrystalReport_354.Value = vVar_6c
    mField_48.MoveFirst
    mField_48.Find "ItemCode = '" & "'"
    CrystalReport_350.Value = vVar_6c
    cbo_Rate.Text = ""
    cbo_300.Text = ""
    cbo_2fc.Text = ""
    cbo_nooflot.Text = ""
    Call Proc_00707b50()
    sVar_34 = "Data_Assign"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_68 As Variant
    Dim vVar_88 As Variant
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    CrystalReport1.Value = vVar_68
    CrystalReport_354.Value = vVar_68
    CrystalReport_350.Value = vVar_68
    Me = 0x4f52a8
    Call Proc_00705630()
    mField_4c.Find "Prog_Name = '" & "SaudaDocNo" & "'"
    cbo_SaudaDocNo.Text = (0 + 1)
    cbo_SaudaNo.AddItem vVar_88
    sVar_30 = "Add_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    Me = "Edit"
    Call Proc_00705630()
    cbo_SaudaNo.AddItem 0
    sVar_30 = "Edit_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Delete_Pro()
    Dim sVar_30 As String
    MsgBox "You have purchased lots according to sauda, the entry cannot be deleted.", 64, "Delete Error"
    MsgBox "Do You Want To Delete Current Record", 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record", 36, "Confirmation" <> 7 Then
    Else
        mRs.BeginTrans
        mRsAux.Delete
        Call Proc_00705d30()
        mRs.CommitTrans
        Me = "INQ."
        If mRsAux.EOF = -1 Then
            If mRsAux.RecordCount > 0 Then
                mRsAux.MoveLast
            End If
        End If
        sVar_30 = "Delete_Pro"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Cancel_Pro()
    Dim sVar_30 As String
    Me = "INQ."
    Call Proc_00705630()
    Call Proc_0070dd40(ctl_348, 0)
    sVar_30 = "Cancel_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub AddRecord_b2e900()
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If 8 = 0 Then
            If "" = Trim(cbo_SaudaNo.Text) Then
                MsgBox "Sauda No is blank, please fill sauda no field.", 64, "Sauda No required"
                cbo_SaudaNo.AddItem 0
                Do
                    Do
                        If CrystalReport1.Value <> "" Then
                            MsgBox "Agent name is not selected, please select the agent.", 64, "Agent required"
                            Do
                                If CrystalReport_354.Value <> "" Then
                                    MsgBox "Supplier name is not selected, please select the supplier.", 64, "Supplier required"
                                End If
                            Loop
                        End If
                        If CrystalReport_350.Value <> "" Then
                            MsgBox "Item name is not selected, please select item.", 64, "Item required"
                        End If
                    Loop
                    MsgBox "Please enter the correct rate.", 64, "Rate required"
                    MsgBox "Please enter the correct rate.", 64, "No. Of LOT required"
                    MsgBox "Please enter the correct rate.", 64, "Meters required"
                    MsgBox "Please fill in the Nooflot field, specify no of lots.", 64, "Lots required"
                Loop
                If mField_58 = 0x4f52a8 Then
                    mSql = "select * from Sauda where SaudaNo = '" & cbo_SaudaDocNo.Text & "'"
                    Call OpenRecordsetCon(mRsCheck, "select * from Sauda where SaudaNo = '" & _
                        cbo_SaudaDocNo.Text & "'", mRs)
                    If mRsCheck.EOF = mRsCheck Then
                        mRsAux.AddNew
                        mField_4c!No_1 = (mField_4c!No_1 + 1)
                        mField_58 = "INQ."
                    Else
                        MsgBox "Duplicate Supp Code Found In Master", 64, "Save Message"
                    End If
                End If
                MsgBox "You have already purchased " & CStr(Val(mRsAux!purlot)) & _
                    " Lots, Sauda cannot be less than purchase.", 64, "Delete Error"
                mSql = "Select * from Sauda " & "where SaudaNo = '" & Trim(cbo_SaudaNo) & "' " & _
                    "  and SaudaDocNo <> " & mRsAux!SaudaDocNo
                Call OpenRecordsetCon(mRsCheck, "Select * from Sauda " & "where SaudaNo = '" & _
                    Trim(cbo_SaudaNo) & "' " & "  and SaudaDocNo <> " & mRsAux!SaudaDocNo, mRs)
                If Not mRsCheck.EOF Then
                    Call Proc_00705630()
                    mField_58 = "INQ."
                    mRsAux.MoveLast
                    Call Proc_0070dd40(ctl_348, 0)
                Else
                    MsgBox "This Supp Name Already Exist In Master", 64, "Save Message"
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00b30160()
    mField_58 = "INQ."
    mRsAux.MoveFirst
    mField_58 = "INQ."
    mRsAux.MoveLast
End Sub
