VERSION 5.00
Begin VB.Form frmChallanPrn
   Caption         =   "frmChallanPrn"
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmChallanPrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmChallanPrn (Forms/Transactions_Textile_Mill_JobWork/frmChallanPrn.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_54 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a8 As Variant
Private mField_dc As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00e17860()
    If ctl_30c.Value <> 65535 Then
        MsgBox "SELECT STARTING NO", 64, "SELECT START"
    End If
End Sub

Private Sub Proc_00e17b40()
    If ctl_310.Value <> 65535 Then
        MsgBox "SELECT ENDING NO", 64, "SELECT END"
    End If
End Sub

Private Sub PrintReport_e17d10(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    If pArg1 = 3 Then
    Else
        CrystalReport1.DataFiles(0) = gDataPath
        CrystalReport1.ReportFileName = App
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App & gDbPassword
        sVar_28 = 0x53d04c
        Call Proc_007171b0()
        CrystalReport1.Action = 1
    End If
End Sub

Private Sub PrintReport_e18410()
    Call Proc_00703b80()
    mField_74 = "select * from IssueMst order by IssueDocNo"
    Set mField_6c = New ADODB.Recordset
    If mField_6c.State = 1 Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
        mField_6c.Close
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    mField_6c.Open "select * from IssueMst order by IssueDocNo", gCon, adOpenDynamic, adLockOptimistic
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    ctl_30c.ReportFileName = "IssueDocDate"
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    ctl_310.ReportFileName = "IssueDocDate"
End Sub

Private Sub DeleteRecord_e18820()
    Dim rs_a8 As ADODB.Recordset
    mField_a8 = 12
    Me = "delete from TEMPCHALLAN3"
    gCon.Execute "delete from TEMPCHALLAN3"
    Me = "delete from TEMPCHALLAN4"
    gCon.Execute "delete from TEMPCHALLAN4"
    Me = "Select * from IssueMst " & "where  IssueDocNo between " & ctl_30c.Value & " and " & ctl_310.Value & _
        " " & "order by IssueDocNo "
    Set rs_a8 = New ADODB.Recordset
    rs_a8.Open "Select * from IssueMst " & "where  IssueDocNo between " & ctl_30c.Value & " and " & _
        ctl_310.Value & " " & "order by IssueDocNo ", gCon, adOpenDynamic, adLockOptimistic
    Do
        mField_74 = "INSERT INTO TEMPCHALLAN3" & _
            "(IssueDocNo,IssueDocDate,ChlnNo,ChlnDate,totPcs,totMtr,Rate,Narr)" & " values (" & _
            CStr(ctl_30c.Value) & ",#" & Format(ctl_30c.Value, "dd-MMM-yyyy") & "','" & ctl_30c.Value & _
            "','" & Format(ctl_30c.Value, "dd-MMM-yyyy") & "'," & " " & ctl_30c.Value & "'" & ctl_30c.Value & _
            "'" & ctl_30c.Value & ",#" & ctl_30c.Value & "')"
        Set Me = New ADODB.Recordset
        If Me.State = 1 Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Me.Close
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.Open Me, gCon, adOpenDynamic, adLockOptimistic
        rs_a8.MoveNext
    Loop
    If Me = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If Me.State = 1 Then
        Set Me = New ADODB.Recordset
    End If
    Set Me = New ADODB.Recordset
    Do
        Do
            Set Me = New ADODB.Recordset
            If Me = 0 Then
                Set mRsCheck = New ADODB.Recordset
            End If
            mField_74 = "Select * from IssueDet " & "where  IssueDocNo = " & "dd-MMM-yyyy" & " " & _
                "order by IssueDocNo,Mtr "
            Set rs_a8 = New ADODB.Recordset
            Do
                mField_74 = "INSERT INTO TEMPCHALLAN4" & "(IssueDocNo,IssueDocDate,SrNo1,Mtr1)" & _
                    " values (" & CStr("dd-MMM-yyyy") & ",#" & Format("dd-MMM-yyyy", "dd-MMM-yyyy") & "'," & _
                    "'" & "dd-MMM-yyyy" & ")"
                Set Me = New ADODB.Recordset
                If Me.State = 1 Then
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    Me.Close
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Me.Open Me, gCon, adOpenDynamic, adLockOptimistic
                mField_54.MoveNext
            Loop
            mField_74 = "update  TEMPCHALLAN4 set " & "SrNo2=" & CStr(0) & ",Mtr2=" & CStr("dd-MMM-yyyy") & _
                " where srno1=" & CStr(0) & " and IssueDocNo = " & "dd-MMM-yyyy"
            Set Me = New ADODB.Recordset
            If Me.State = 1 Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Me.Close
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Me.Open Me, gCon, adOpenDynamic, adLockOptimistic
            mField_54.MoveNext
        Loop
        Set mRsCheck = New ADODB.Recordset
    Loop
End Sub
