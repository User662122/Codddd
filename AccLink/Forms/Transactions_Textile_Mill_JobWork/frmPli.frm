VERSION 5.00
Begin VB.Form frmPli
   Caption         =   "frmPli"
   Begin VB.TextBox txt_314
   End
   Begin VB.TextBox txt_31c
   End
End
Attribute VB_Name = "frmPli"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPli (Forms/Transactions_Textile_Mill_JobWork/frmPli.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 17)
' =============================================================================

Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_80 As Variant
Private mField_88 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_b8 As Variant
Private mField_c0 As Variant
Private mField_c8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00749ee0()
    mRsAux.MoveFirst
    mRs.Find "parent_code = '" & 0!acc_code & "'"
    If Not mRs.EOF Then
        MsgBox "Group Code Zoom Inquiry Not Available", 64, "Message"
    Else
        mField_80 = Trim(ctl_30c.Value)
        mRsAux.Requery
    End If
End Sub

Private Sub QueryData_74a8a0()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    mField_68 = "select * from AccMst " & "order by name"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from AccMst " & "order by name", gCon, adOpenDynamic, adLockOptimistic
    mField_60 = "A000000000"
End Sub

Private Sub QueryData_74aa60()
    Dim rs_78 As ADODB.Recordset
    Dim rs_7c As ADODB.Recordset
    Dim vVar_19c As Variant
    Dim vVar_24 As Variant
    Dim vVar_5c As Variant
    Dim vVar_a4 As Variant
    Dim vVar_f0 As Variant
    mField_68 = "select * from accbom " & "Order by parent_code,compon_code"
    Set rs_78 = New ADODB.Recordset
    rs_78.Open "select * from accbom " & "Order by parent_code,compon_code", gCon, adOpenDynamic, adLockOptimistic
    ctl_30c.WindowTitle = rs_78
    mRsAux.MoveFirst
    mRsAux.Find "acc_code = '" & mField_60 & "'"
    ctl_30c.Value = ""
    If Not mRsAux.EOF Then
        ctl_30c.Value = "-"
        ctl_30c.Value = CStr(0)
        ctl_30c.Value = vVar_a4 & mRsAux!Name
        ctl_30c.Value = Format(mRsAux!cl_bal, "#########0.00")
    End If
    mField_4 = mField_60
    rs_78.MoveFirst
    rs_78.Find "parent_code = '" & mField_60 & "'"
    Do
        Do
            vVar_5c = rs_78!compon_code
            If "A000000002" = rs_78!compon_code Then
                ctl_30c.WindowTitle = rs_78!compon_code
                ctl_30c.Value = "-"
                ctl_30c.Value = CStr(1)
                mRsAux.MoveFirst
                mRsAux.Find "acc_code = '" & rs_78!compon_code & "'"
                ctl_30c.Value = "acc_code = '" & rs_78!compon_code & mRsAux!Name
                If "D" = mRsAux!cl_dbcr Then
                    ctl_30c.Value = Format(mRsAux!cl_bal, "#########0.00")
                    If "A000000003" = mRsAux!cl_bal Then
                    Else
                        If "A000000004" = mRsAux!cl_bal Then
                            ctl_30c.Value = Format(rs_7c!cl_bal, "#########0.00")
                        End If
                    End If
                End If
            End If
            rs_78.MoveFirst
            rs_78.Find "parent_code = '" & rs_78!compon_code & "'"
        Loop
        ctl_30c.Value = ""
        Do
            Do
                rs_78.MoveNext
            Loop
        Loop
    Loop
    ctl_30c.WindowTitle = vVar_24
    ctl_30c.Value = ""
    ctl_30c.Value = CStr(0)
    ctl_30c.Value = "NET PROFIT ..."
    ctl_30c.Value = Format((-1 * rs_7c!cl_bal), "#########0.00")
    ctl_30c.WindowTitle = vVar_19c
    ctl_30c.Value = ""
    ctl_30c.Value = CStr(0)
    ctl_30c.Value = "NET LOSS ..."
    ctl_30c.Value = Format(vVar_f0, "#########0.00")
End Sub

Private Sub QueryData_74dfd0()
    Dim rs_78 As ADODB.Recordset
    Dim vVar_5c As Variant
    mField_68 = "select * from accbom " & "Order by compon_code,parent_code"
    Set rs_78 = New ADODB.Recordset
    rs_78.Open "select * from accbom " & "Order by compon_code,parent_code", gCon, adOpenDynamic, adLockOptimistic
    ctl_30c.WindowTitle = 0
    ctl_30c.Value = 240
    ctl_30c.Value = 0
    ctl_30c.Value = 6000
    ctl_30c.Value = 1400
    ctl_30c.Value = "Account Name"
    ctl_30c.Value = "Cr. Amt."
    ctl_30c.Value = "Db. Amt."
    mRs.MoveFirst
    mRs.Find "compon_code = '" & mField_60 & "'"
    mField_4 = mField_60
    Do
        If Not mRs.EOF Then
            If Not (mRs!compon_code <> vVar_5c) Then
                vVar_5c = mRs!parent_code
                mSql = mRs!parent_code
                mRs.MoveFirst
                mRs.Find "compon_code = '" & mRs!parent_code & "'"
            End If
        End If
    Loop
    Do
        Do
            mRs.MoveNext
        Loop
    Loop
    Do
        If mRs >= 0 Then
            ctl_30c.WindowTitle = ctl_30c
            ctl_30c.Value = ""
            ctl_30c.Value = CStr(0)
            ctl_30c.Value = gCompName
        End If
    Loop
End Sub
