VERSION 5.00
Begin VB.Form frmIML
   Caption         =   "frmIML"
   Begin VB.ComboBox cbo_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmIML"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmIML (Forms/Reports_Ledger_FinalAccounts/frmIML.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_2b0 As Variant
Private mField_3e As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_79bd50(ByRef pArg1 As Variant)
    Dim sVar_2c As String
    On Error GoTo ErrHandler
    If pArg1 = 3 Then
    Else
        CrystalReport1.DataFiles(0) = CrystalReport1
        CrystalReport1.ReportFileName = App
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App & gDbPassword
        CrystalReport1.Value = App & gDbPassword
        CrystalReport1.Value = gCompAdr2
        CrystalReport1.Value = gCompCity
        CrystalReport1.Value = 0
        sVar_2c = 0x4fe118
        Call Proc_007171b0()
        CrystalReport1.Action = 1
        Call Proc_00999cc0()
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmIML", "PrintReport_79bd50", Err.Number, Err.Description)
End Sub

Private Sub Proc_0079cd50()
    Call Proc_00703b80()
End Sub

Private Sub Proc_0079ce00()
    If "" = Trim(cbo_304) Then
        cbo_304.Text = "0.00"
    End If
    If cbo_304 <> 0 Then
        MsgBox "Invalid Number", 64, "Message"
    Else
        cbo_304.Text = Format(Val(cbo_304.Text), "#####0.000")
    End If
End Sub

Private Sub QueryData_79d150()
    Dim rs_44 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sVar_14 As String
    Dim sVar_1c As String
    Dim vVar_14 As Variant
    Set rs_44 = New ADODB.Recordset
    rs_44.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    sVar_14 = 0x4fe118
    Call GetPrintSetup()
    mRsAux = vVar_14
    Do
        If Not rs_44.EOF Then
            sVar_14 = "#####0.000"
            Call Proc_00705fd0()
            sVar_1c = "#####0.000"
            Call Proc_00705fd0()
            rs_44.MoveNext
        End If
    Loop
    sSqlQuery = "select * from item "
    sSqlQuery = "where name between '"
    sSqlQuery = "order by name"
End Sub
