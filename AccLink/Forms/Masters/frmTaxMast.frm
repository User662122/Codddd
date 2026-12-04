VERSION 5.00
Begin VB.Form frmTaxMast
   Caption         =   "frmTaxMast"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.CheckBox chk_30c
   End
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_hsn_code
   End
   Begin VB.TextBox txt_tax_per
   End
End
Attribute VB_Name = "frmTaxMast"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTaxMast (Forms/Masters/frmTaxMast.frm)
' SQL/ADO Procs : 10 (Total Procedures in Binary: 32)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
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
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0071d580()
    mRs.MoveFirst
    mRs.Find "name = '" & ctl_310.Value & "'"
    If mRs.EOF Then
        MsgBox "please Select TAX From List", 64, "Message"
    Else
    End If
End Sub

Private Sub QueryData_71deb0()
    Dim rs_28 As ADODB.Recordset
    Dim vVar_10c As Variant
    mSql = "update comploc set mst_flag = '0'"
    Do
        mSql = "select * from comploc " & "where companyno = " & chk_30c.Value & " " & "  and location = '" & "'"
        Set rs_28 = New ADODB.Recordset
        Do
            If Format(vVar_10c, "yyyymmdd") = Format(0, "yyyymmdd") Then
                Call OpenConnection()
                mSql = "select a.*,ucase(hsn_code) AS UNAME from Taxmast a order by hsn_code"
                Call OpenRecordsetCon(rs_28, "select a.*,ucase(hsn_code) AS UNAME from Taxmast a order by hsn_code", gConTarget)
            End If
        Loop
    Loop
    Call Proc_0070dd40(ctl_314, 0)
End Sub

Private Sub QueryData_71fd80()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_20 As String
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    mSql = "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & "order by a.companyno,b.location"
    Set rs_38 = New ADODB.Recordset
    rs_38.Open "select a.*, b.location,b.mst_flag " & "from company a, comploc b " & _
        "where a.companyno = b.companyno " & _
        "order by a.companyno,b.location", gConMain, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_38.EOF Then
            If 0x4f2078 = rs_38!mst_flag Then
            Else
                vVar_6c.Value = 0
            End If
            rs_38.MoveNext
        End If
    Loop
    mSql = "select * from TaxMast " & "order by hsn_code,name"
    Call OpenRecordsetCon(mRs, "select * from TaxMast " & "order by hsn_code,name", gCon)
    mField_5c = "INQ."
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
    Exit Sub
ErrHandler:
    Call Error_Log("frmTaxMast", "QueryData_71fd80", Err.Number, Err.Description)
End Sub

Private Sub QueryData_720e30()
    On Error GoTo ErrHandler
    If Not ("" = Trim(txt_hsn_code.Text)) Then
        If mField_5c = 0x4f52a8 Then
            mSql = "select * from TaxMast " & "where ucase(hsn_Code) = '" & UCase(txt_hsn_code.Text) & "'"
            Call OpenRecordsetCon(0, "select * from TaxMast " & "where ucase(hsn_Code) = '" & _
                UCase(txt_hsn_code.Text) & "'", gCon)
            If rsTemp.EOF Then
                MsgBox "Duplicate HSN Code Found In Master", 64, "Duplicate Entry"
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmTaxMast", "QueryData_720e30", Err.Number, Err.Description)
End Sub

Private Sub QueryData_721650()
    On Error GoTo ErrHandler
    If Not ("" = Trim(txt_Name.Text)) Then
        If mField_5c = 0x4f52a8 Then
            mSql = "select * from TaxMast " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
            Call OpenRecordsetCon(mRsAux, "select * from TaxMast " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "'", gCon)
            If mRsAux.EOF Then
                MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
            End If
            Do
                If mField_5c = "Edit" Then
                    mSql = "select * from TaxMast " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & _
                        "  and HSn_code <> '" & mRs!hsn_code & "'"
                    Call OpenRecordsetCon(0, "select * from TaxMast " & "where ucase(name) = '" & _
                        UCase(txt_Name.Text) & "' " & "  and HSn_code <> '" & mRs!hsn_code & "'", gCon)
                    If rsTemp.EOF Then
                        MsgBox "HSN Code Name Already Exist In Master", 64, "Duplicate Entry"
                    End If
                End If
            Loop
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmTaxMast", "QueryData_721650", Err.Number, Err.Description)
End Sub

Private Sub SaveRecord_7220a0()
    mRs!Name = txt_Name.Text
    mRs!hsn_code = txt_hsn_code.Text
    mRs!tax_per = Val(txt_tax_per.Text)
    mRs.Update
End Sub

Public Sub Data_Assign()
    Dim sVar_28 As String
    Dim sVar_34 As String
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRs.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
        If mRs.RecordCount <> 94 Then
        Else
            sVar_34 = "Data Assign"
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub QueryData_723220()
    Dim vVar_6c As Variant
    On Error GoTo ErrHandler
    mSql = "select * from item " & "where HSN_Code = '" & txt_hsn_code.Text & "'"
    Call OpenRecordsetCon(mRsCheck, "select * from item " & "where HSN_Code = '" & txt_hsn_code.Text & "'", gCon)
    MsgBox "HSN Code Relation Found In Item Master : " & txt_hsn_code.Text & vVar_6c & _
        "Please Remove Item Relation", 64, "Message"
    MsgBox "Do You Want To Delete Current Record " & txt_hsn_code.Text & vVar_6c & "HSN Name  :  " & _
        "Message", 36, "Confirmation"
    If MsgBox "Do You Want To Delete Current Record " & txt_hsn_code.Text & vVar_6c & "HSN Name  :  " & "Message", 36, "Confirmation" = 7 Then
        Call Proc_00705d30()
        mField_5c = "INQ."
    Else
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmTaxMast", "QueryData_723220", Err.Number, Err.Description)
End Sub

Private Sub AddRecord_723b70()
    On Error GoTo ErrHandler
    If gVar_1893240 <> 0 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
        If MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry" = 7 Then
            If "" = Trim(txt_hsn_code.Text) Then
                MsgBox "HSN Code Require", 64, "Message"
                Do
                    If mField_5c = 0x4f52a8 Then
                        mSql = "select * from TaxMast " & "where ucase(name) = '" & UCase(txt_Name.Text) & "'"
                        Call OpenRecordsetCon(mRsAux, "select * from TaxMast " & "where ucase(name) = '" & _
                            UCase(txt_Name.Text) & "'", gCon)
                        If Not mRsAux.EOF Then
                            gCon.BeginTrans
                            mRs.AddNew
                            mField_58 = mField_5c
                            mField_5c = "INQ."
                        Else
                            MsgBox "Duplicate Name Found In Master", 64, "Duplicate Entry"
                        End If
                    End If
                Loop
            End If
        End If
        If "INQ." = "Edit" Then
            mSql = "select * from TaxMast " & "where ucase(name) = '" & UCase(txt_Name.Text) & "' " & _
                "  and HSN_Code <> '" & mRs!hsn_code & "'"
            Call OpenRecordsetCon(mRsAux, "select * from TaxMast " & "where ucase(name) = '" & _
                UCase(txt_Name.Text) & "' " & "  and HSN_Code <> '" & mRs!hsn_code & "'", gCon)
            If Not mRsAux.EOF Then
                gCon.BeginTrans
                mField_58 = "INQ."
            Else
                MsgBox "HSN Code Name Already Exist In Master", 64, "Duplicate Entry"
            End If
            Call Proc_00705630()
            mField_5c = "INQ."
            gCon.CommitTrans
            Call Proc_0070dd40(ctl_314, 0)
            If gVar_1893278 <> 0 Then
                Call Proc_00717960()
            Else
                Call Proc_0070dd40(ctl_314, 0)
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmTaxMast", "AddRecord_723b70", Err.Number, Err.Description)
End Sub

Private Sub Proc_00724980()
    On Error GoTo ErrHandler
    mField_5c = "INQ."
    mRs.MoveFirst
    mField_5c = "INQ."
    mRs.MoveLast
    Exit Sub
ErrHandler:
    Call Error_Log("frmTaxMast", "Proc_00724980", Err.Number, Err.Description)
End Sub
