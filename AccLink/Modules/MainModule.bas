Attribute VB_Name = "MainModule"
Option Explicit

' =============================================================================
' Module/Object : MainModule (Modules/MainModule.bas)
' SQL/ADO Procs : 25 (Total Procedures in Binary: 61)
' =============================================================================

' --- Global Database Connections & Recordsets ---
Public gDbType As Integer              ' 0 = MS Access (Jet 4.0 OLEDB), <>0 = SQL Server (SQLOLEDB.1)
Public gCon As ADODB.Connection        ' Active Company/Year DB (\DBF\Accurate.Mdb)
Public gConMain As ADODB.Connection    ' Master Company/Location DB (\dbf\accmain.mdb)
Public gConTarget As ADODB.Connection  ' Target Sync/Transfer DB Connection
Public gConLog As ADODB.Connection     ' Error Audit DB (\DBF\Accurate_Log.Mdb)
Public gConPass As ADODB.Connection    ' User Security DB (\AccPass.Mdb)
Public gRsPass As ADODB.Recordset
Public gRs As ADODB.Recordset

' --- Global Session, Company & Security Variables ---
Public gConStr As String
Public gDataPath As String
Public gDbPassword As String
Public gCompanyNo As Integer
Public gLocationCode As String
Public gUserName As String
Public gFirstDate As Date
Public gLastDate As Date
Public gCompName As String
Public gCompAdr1 As String
Public gCompAdr2 As String
Public gCompAdr3 As String
Public gCompCity As String
Public gSeries As String
Public gDefaultTranType As String
Public gCurrentTranType As String
Public gReportWhere As String
Public gSql As String
Public gCanAdd As Boolean
Public gCanEdit As Boolean
Public gCanDelete As Boolean
Public gReadOnlyMode As Boolean
Public gFormVisible As String
Public gAddon1 As String
Public gAddon2 As String
Public gAddon3 As String

Public Sub OpenCompanyDB(ByRef pArg1 As Variant)
    gCon.CommandTimeout = 100
    gCon.CursorLocation = adUseClient
    If pArg1 & "\Accurate.Mdb" <> "" Then
        MsgBox "File Not Found - " & pArg1 & "\Accurate.Mdb", 16, "Accurate Message"
    End If
    gCon.Open gConStr
End Sub

Public Sub OpenConnection(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant)
    If gDbType = 0 Then
        pArg3.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & pArg1 & _
            "\Accurate.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=" & gDbPassword
    Else
    End If
End Sub

Public Sub OpenPassDB(ByRef pArg1 As Variant)
    gConPass.CommandTimeout = 100
    gConPass.CursorLocation = adUseClient
    gConPass.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & pArg1 & _
        "\AccPass.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=accpass0"
End Sub

Public Sub GetPrintSetup(ByRef pArg1 As Variant)
    Dim rs_4c As ADODB.Recordset
    Dim sVar_3c As String
    Dim vVar_38 As Variant
    sVar_3c = gVar_189304c
    Set rs_4c = New ADODB.Recordset
    vVar_38 = "select * from print where prog_name = '" & pArg1 & "'"
    rs_4c.Open "select * from print where prog_name = '" & pArg1 & "'", gCon, adOpenKeyset, adLockOptimistic
    If gVar_1893270 = 0 Then
    Else
        rs_4c.Update
        If Format(rs_4c!print_date, 0x4f1b44) <> Format(rs_4c!print_date, 0x4f1b38) Then
            rs_4c.Fields(0x4f1c30) = 1
            rs_4c.Update
        Else
            8.Fields(0x4f1c30) = (rs_4c.Fields(0x4f1c30) + 1)
            rs_4c.Update
        End If
    End If
End Sub

Private Sub Proc_00705fd0()
    Dim sVar_18 As String
    Dim vVar_48 As Variant
    sVar_18 = ("" + vVar_48)
End Sub

Private Sub Proc_00706420(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    If 10 < Len(Trim(pArg1)) Then
        MsgBox "Invalid Date", 48, "Error"
    Else
        sVar_18 = "JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC"
    End If
End Sub

Private Sub Proc_007067d0(ByRef pArg1 As Variant)
    If Not (IsDate(pArg1)) Then
    Else
        MsgBox "Date Formate : DD/MM/YYYY", 48, "Error"
    End If
End Sub

Private Sub Proc_00707660()
    Dim sVar_14 As String
    sVar_14 = "C"
End Sub

Private Sub Proc_007076e0()
    Dim sVar_14 As String
    Dim sVar_18 As String
    sVar_18 = "10000000001"
    Call Proc_00706b80()
    sVar_14 = "11100111001"
    sVar_14 = "11100000001"
    sVar_14 = "11100111111"
    sVar_14 = "11100100111"
    sVar_14 = "11100000001"
    sVar_14 = "11100111111"
    Call Proc_00706b80()
End Sub

Private Sub Proc_00707b50(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_18 As String
    Dim sVar_1c As String
    sVar_1c = "10000000001"
    Call Proc_00706fc0()
    sVar_18 = "11100111001"
    sVar_18 = "11100000001"
    sVar_18 = "11100100111"
    sVar_18 = "11100111111"
    sVar_18 = "11100100111"
    sVar_18 = "11100000001"
    sVar_18 = "11100111001"
    sVar_18 = "11100111111"
    Call Proc_00706fc0()
    If 7 < 12 Then
        Call Proc_0070dd40(pArg2, 7)
    End If
End Sub

Public Function GetSeries(ByRef pArg1 As Variant) As Variant
    pArg1.MoveFirst
    MsgBox "Control File Error..", 48, "Error"
End Function

Public Sub OpenRecordset(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    4.Open 8, -60, adOpenDynamic, adLockOptimistic
End Sub

Public Sub OpenRecordsetCon(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant)
    4.Open 8, -60, adOpenDynamic, adLockOptimistic
End Sub

Public Sub PostLedgerVoucher(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant, ByRef pArg8 As Variant, ByRef pArg9 As Variant, ByRef pArg10 As Variant, ByRef pArg11 As Variant, ByRef pArg12 As Variant)
    Do
        Do
            If Not (IsNull(pArg12)) Then
                If Not (IsNull(pArg12)) Then
                    Call Proc_00707580()
                    Call Proc_00707660()
                End If
            End If
        Loop
    Loop
End Sub

Public Sub CompactDatabaseFile(ByRef pArg1 As Variant)
    Dim vVar_38 As Variant
    On Error GoTo ErrHandler
    If vVar_38 <> "" Then
        Kill App.Path & "\ACCCompact.mdb"
    End If
    FileCopy App.Path & "\ACCCompact.mdb", pArg1
    Kill App.Path & "\ACCCompact.mdb"
    MsgBox "Data Successfully Repair / Compect", 64, "Success"
    MsgBox "Error In Process .." & "Data Successfully Repair / Compect" & _
        "Clos All Open Application And Try Again", 64, "UnSuccess"
    Exit Sub
ErrHandler:
    Call Error_Log("MainModule", "CompactDatabaseFile", Err.Number, Err.Description)
End Sub

Public Sub CheckUserFormRights()
    Dim sSqlQuery As String
    gCanAdd = Right(gDataPath, 5)
    gCanEdit = Right(gDataPath, 5)
    gCanDelete = Right(gDataPath, 5)
    sSqlQuery = "select * from passline "
    sSqlQuery = "where companyno = "
End Sub

Public Sub ApplyMenuSecurity()
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim rs_20 As ADODB.Recordset
    Dim sSql_1c As String
    Dim vVar_24 As Variant
    Dim vVar_8c As Variant
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from pass " & "where companyno = " & CStr("select * from pass " & _
        "where companyno = ") & " " & "  and location = '" & Left(Right(gDataPath, 5), 4) & _
        "'", gConPass, adOpenDynamic, adLockOptimistic
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from passline " & "where companyno = " & CStr(vVar_24) & " " & "  and location = '" & _
        Left(Right(gDataPath, 5), 4) & "'", gConPass, adOpenDynamic, adLockOptimistic
    sSql_1c = "select * from sysmenu order by menu_no,form_no"
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select * from sysmenu order by menu_no,form_no", gConPass, adOpenDynamic, adLockOptimistic
    rs_18.AddNew
    rs_18!companyno = vVar_8c
    rs_18!location = Left(Right(gDataPath, 5), 4)
    rs_18!user_name = "SYSTEM"
    rs_18!user_pass = "MANAGER"
    rs_18!full_name = "Administrator Of FAS"
    rs_18!user_init = "ADMIN"
    Do
        rs_20.AddNew
        rs_20!companyno = vVar_8c
        rs_20!location = Left(Right(gDataPath, 5), 4)
        rs_20!user_name = "SYSTEM"
        rs_20!user_pass = "MANAGER"
        rs_20!form_caption = rs_14!form_caption
        rs_20!f_enable = rs_14!form_caption
        rs_20!f_add = 0
        rs_20!f_edit = 0
        rs_20!f_delete = 0
    Loop
End Sub

Private Sub Proc_0070c930(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg2
End Sub

Public Sub LoadSysSetup()
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim sSql_1c As String
    sSql_1c = "select * from Addons"
    Call OpenRecordset(rs_18, "select * from Addons")
    sSql_1c = "select * from syssetupo"
    Call OpenRecordset(rs_14, "select * from syssetupo")
    If rs_14.RecordCount > 0 Then
        rs_14.MoveFirst
        rs_14.Find "field_name = 'A.E.D'"
    Else
    End If
    If rs_14.EOF Then
        rs_14.AddNew
        rs_14!field_name = "A.E.D"
        rs_14!Value = "N"
        rs_14.Update
        rs_14.Requery
        rs_14.Find "field_name = 'A.E.D'"
    End If
    If Not rs_14.EOF Then
        gAddon1 = 0!Value
    End If
    rs_14.Find "field_name = 'B.E.D'"
    If rs_14.EOF Then
        rs_14.AddNew
        rs_14!field_name = "B.E.D"
        rs_14!Value = "N"
        rs_14.Update
        rs_14.Requery
        rs_14.Find "field_name = 'B.E.D'"
    End If
    If Not rs_14.EOF Then
        gAddon2 = 0!Value
    End If
    rs_14.Find "field_name = 'S.E.D'"
    If rs_14.EOF Then
        rs_14.AddNew
        rs_14!field_name = "S.E.D"
        rs_14!Value = "N"
        rs_14.Update
        rs_14.Requery
        rs_14.Find "field_name = 'S.E.D'"
    End If
    If Not rs_14.EOF Then
        gAddon3 = 0!addons
    End If
End Sub

Public Sub UpdateBOMLevel_Master(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant)
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_34 As String
    Dim vVar_104 As Variant
    Dim vVar_50 As Variant
    Dim vVar_fc As Variant
    On Error GoTo ErrHandler
    sSql_34 = "select max(lVL) from accmst"
    sSql_34 = "select max(lVL) from accmst where grp_flag = 'Y'"
    Set rs_28 = New ADODB.Recordset
    If rs_28 = 0 Then
        Set rs_28 = New ADODB.Recordset
    Else
    End If
    rs_28.Open "select max(lVL) from accmst where grp_flag = 'Y'", 0, adOpenDynamic, adLockOptimistic
    If rs_28 = 0 Then
        Set rs_28 = New ADODB.Recordset
    Else
    End If
    pArg1.WindowTitle = 0x42c80000
    Do
        Set rs_28 = New ADODB.Recordset
        If rs_28 = 0 Then
            Set rs_28 = New ADODB.Recordset
        Else
        End If
        rs_28.Open "Select a.*, B.* from accmst a, accbom b " & _
            " Where Grp_Flag = 'Y' and a.Acc_Code = b.Compon_Code  " & "And right(a.Final_Grp,1) in (" & _
            pArg5 & ") " & "  and a.lvl = " & CStr(1) & " " & " order by Acc_code " & _
            " order by bls_code,name,Acc_code ", vVar_104, vVar_fc, vVar_50
        If rs_28 = 0 Then
            Set rs_28 = New ADODB.Recordset
        Else
        End If
        If rs_28.RecordCount > 0 Then
            If rs_28 = 0 Then
                Set rs_28 = New ADODB.Recordset
            Else
            End If
            rs_28.MoveFirst
        End If
        Do
            If rs_28 = 0 Then
                Set rs_28 = New ADODB.Recordset
            Else
            End If
            If Not rs_28.EOF Then
                If rs_28 = 0 Then
                    Set rs_28 = New ADODB.Recordset
                Else
                End If
                If rs_28 = 0 Then
                    Set rs_28 = New ADODB.Recordset
                Else
                End If
                If rs_28 = 0 Then
                    Set rs_28 = New ADODB.Recordset
                Else
                End If
                If rs_28 = 0 Then
                    Set rs_28 = New ADODB.Recordset
                Else
                End If
                If pArg7 = -1 Then
                    If rs_28 = 0 Then
                        Set rs_28 = New ADODB.Recordset
                    Else
                    End If
                    If "Y" <> rs_28!Name Then
                        If rs_28 = 0 Then
                            Set rs_28 = New ADODB.Recordset
                        Else
                        End If
                        If rs_28 = 0 Then
                            Set rs_28 = New ADODB.Recordset
                        Else
                        End If
                    End If
                Else
                    If rs_28 = 0 Then
                        Set rs_28 = New ADODB.Recordset
                    Else
                    End If
                    If rs_28 = 0 Then
                        Set rs_28 = New ADODB.Recordset
                    Else
                    End If
                End If
                If rs_28 = 0 Then
                    Set rs_28 = New ADODB.Recordset
                Else
                End If
                rs_28.MoveNext
            End If
        Loop
    Loop
    If rs_28 = 0 Then
        Set rs_28 = New ADODB.Recordset
    Else
    End If
    rs_28.MoveFirst
    MsgBox CStr(rs_28.RecordCount) & "Select a.*, B.* from accmst a, accbom b " & _
        " Where Grp_Flag = 'Y' and a.Acc_Code = b.Compon_Code  " & "And right(a.Final_Grp,1) in (" & pArg5 & _
        ") " & "  and a.lvl = ", 0
    sSqlQuery = " Where a.Acc_Code = b.Compon_Code  "
    Exit Sub
ErrHandler:
    Call Error_Log("MainModule", "UpdateBOMLevel_Master", Err.Number, Err.Description)
End Sub

Public Sub UpdateBOMLevel_Tree()
    Dim rs_1c As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_34 As String
    sSql_34 = "update AccMst set LVL = 0"
    Set rs_24 = New ADODB.Recordset
    Do
        Set rs_1c = New ADODB.Recordset
        Do
            Set rs_1c = New ADODB.Recordset
            Set rs_24 = New ADODB.Recordset
            Do
                Do
                    Set rs_24 = New ADODB.Recordset
                    rs_24!0x4f321c = rs_24
                    Set rs_24 = New ADODB.Recordset
                    Set rs_1c = New ADODB.Recordset
                    rs_24!final_grp = rs_1c!final_grp
                    Set rs_24 = New ADODB.Recordset
                Loop
            Loop
            Set rs_24 = New ADODB.Recordset
            Set rs_1c = New ADODB.Recordset
        Loop
    Loop
    Set rs_1c = New ADODB.Recordset
    sSqlQuery = "where Acc_Code = 'A000000001' "
    sSqlQuery = "Select a.*, B.* from accmst a, accbom b "
    sSqlQuery = " Where a.Acc_Code = b.Compon_Code  "
    sSqlQuery = " order by Acc_code "
End Sub

Public Sub Error_Log(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant)
    gConLog.Open gConStr
    gConLog.Execute "insert into Error_Log (Date_Time,Form_Name,Procedure_Name,Error_No,Error_Desc) " & _
        " VALUES('" & Format(Date, "dd-mmm-yyyy") & "','" & pArg1 & "','" & pArg2 & "','" & pArg3 & "','" & _
        pArg4 & "')"
End Sub

Private Sub Proc_00711b20()
    Dim vVar_44 As Variant
    If 0 > vVar_44 Then
        Call Proc_00711d30()
    Else
        Call Proc_00711d30()
    End If
End Sub

Private Sub Proc_00711d30()
    Call Proc_007124b0()
    Call Proc_00712660()
    Call Proc_007124b0()
    Call Proc_00712660()
    Call Proc_007124b0()
    Call Proc_00712660()
    Call Proc_007124b0()
    Call Proc_00712660()
    Call Proc_007124b0()
    Call Proc_00711d30()
End Sub

Private Sub Proc_007124b0(ByRef pArg1 As Variant)
    Dim sVar_14 As String
    If pArg1 = 0x3ff00000 Then
        sVar_14 = 0x4f3668
    Else
        sVar_14 = 0x4f32b4
        sVar_14 = "Three"
        sVar_14 = "Four"
        sVar_14 = "Five"
        sVar_14 = 0x4f30ec
        sVar_14 = "Seven"
        sVar_14 = "Eight"
        sVar_14 = "Nine"
    End If
End Sub

Private Sub Proc_00712660(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    Call Proc_007124b0()
    If pArg1 = 0 Then
        If pArg1 = 0x40240000 Then
            sVar_18 = 0x4f385c
        Else
            If 0x4f385c = 0x4f385c Then
                sVar_18 = "Eleven"
                If "Eleven" = "Eleven" Then
                    sVar_18 = "Twelve"
                    If "Twelve" = "Twelve" Then
                        sVar_18 = "Thirteen"
                        If "Thirteen" = "Thirteen" Then
                            sVar_18 = "Fourteen"
                            sVar_18 = "Fifteen"
                            sVar_18 = "Sixteen"
                            sVar_18 = "Seventeen"
                            sVar_18 = "Eighteen"
                            sVar_18 = "Nineteen"
                            sVar_18 = "Twenty"
                            sVar_18 = "Thirty"
                            sVar_18 = "Fourty"
                            sVar_18 = "Fifty"
                            sVar_18 = "Sixty"
                            sVar_18 = "Seventy"
                            sVar_18 = "Eighty"
                            sVar_18 = "Ninty"
                        Else
                            Call Proc_00712660()
                            Call Proc_007124b0()
                        End If
                    End If
                End If
            End If
        End If
    End If
End Sub

Public Sub RebuildAccountHierarchy(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant)
    Dim sSql_34 As String
    Dim vVar_0 As Variant
    Dim vVar_104 As Variant
    Dim vVar_50 As Variant
    Dim vVar_78 As Variant
    On Error GoTo ErrHandler
    sSql_34 = "select max(lVL) from accmst"
    sSql_34 = "select max(lVL) from accmst where grp_flag = 'Y'"
    0x1893210.Open "select max(lVL) from accmst where grp_flag = 'Y'", 0, adOpenForwardOnly, 0x428cb6
    0x1893210.Open "select max(lVL) from accmst where grp_flag = 'Y'", -20, vVar_0, adLockOptimistic
    pArg1.WindowTitle = 0x42c80000
    Do
        If 1 <= vVar_50 Then
            0x1893210.Open "Select a.*, B.* from accmst a, accbom b " & _
                " Where (a.Acc_Code = b.Compon_Code  " & "And a.Grp_Flag = 'Y' " & " And " & pArg6 & " " & _
                " And right(a.Final_Grp,1) in (" & pArg5 & ") " & "  and a.lvl = " & CStr(1) & ") " & _
                " order by Acc_code " & " order by bls_code,name,Acc_code ", 4, vVar_104, 0x42c80000
            0x1893210.Open "Select a.*, B.* from accmst a, accbom b " & _
                " Where (a.Acc_Code = b.Compon_Code  " & "And a.Grp_Flag = 'Y' " & " And " & pArg6 & " " & _
                " And right(a.Final_Grp,1) in (" & pArg5 & ") " & "  and a.lvl = " & CStr(1) & ") " & _
                " order by Acc_code " & " order by bls_code,name,Acc_code ", vVar_50, 0x4f2ddc, vVar_78
            If 0x1893210.RecordCount > 0 Then
                0x1893210.MoveFirst
            End If
            Do
                If Not 0x1893210.EOF Then
                    0x1893210.MoveNext
                End If
            Loop
        End If
    Loop
    If 0x1893210.RecordCount <> 35602 Then
    Else
        MsgBox CStr(0x1893210.RecordCount) & "Select a.*, B.* from accmst a, accbom b " & _
            " Where (a.Acc_Code = b.Compon_Code  " & "And a.Grp_Flag = 'Y' " & " And " & pArg6 & " " & _
            " And right(a.Final_Grp,1) in (" & pArg5 & ") " & "  and a.lvl = ", 0
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("MainModule", "RebuildAccountHierarchy", Err.Number, Err.Description)
End Sub

Public Sub InitDefaultTranTypes(ByRef pArg1 As Variant)
    Dim rs_2c As ADODB.Recordset
    Dim sSql_28 As String
    Dim vVar_100 As Variant
    Dim vVar_108 As Variant
    Dim vVar_184 As Variant
    Dim vVar_30 As Variant
    pArg1.WindowTitle = 0x42c80000
    sSql_28 = "Select * from TranType "
    Set rs_2c = New ADODB.Recordset
    rs_2c.Open "Select * from TranType ", vVar_108, vVar_100, 0
    Do
        If rs_2c = 0 Then
            Set rs_2c = New ADODB.Recordset
        Else
        End If
        If Not rs_2c.EOF Then
            If rs_2c = 0 Then
                Set rs_2c = New ADODB.Recordset
            Else
            End If
            If rs_2c = 0 Then
                Set rs_2c = New ADODB.Recordset
            Else
            End If
            If rs_2c = 0 Then
                Set rs_2c = New ADODB.Recordset
            Else
            End If
            If rs_2c = 0 Then
                Set rs_2c = New ADODB.Recordset
            Else
            End If
            If rs_2c = 0 Then
                Set rs_2c = New ADODB.Recordset
            Else
            End If
            rs_2c.MoveNext
        End If
    Loop
    MsgBox CStr(vVar_184) & vVar_30, 0
End Sub

Private Sub Proc_007171b0(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant)
    Call GetPrintSetup()
    MsgBox "Print File Name : " & Right(pArg4, 11), 0
End Sub

Public Sub GetHelpNar()
    Dim rs_14 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_14 = New ADODB.Recordset
    sSqlQuery = "select description from HelpNar where shortkey = '"
End Sub

Public Sub GetHelpToolTip()
    Dim rs_1c As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_1c = New ADODB.Recordset
    sSqlQuery = "Select Description from HelpToolTip where TranType = '"
End Sub

Public Function IsRecordExist() As Variant
    Dim sSqlQuery As String
    Call OpenRecordsetCon(gRs, gSql, gCon)
    gRs.Close
    sSqlQuery = "select * from "
    sSqlQuery = " where "
End Function

Public Sub FillComboSQL()
    Dim rs_14 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_14 = New ADODB.Recordset
    rs_14.Open gVar_18930a0, gCon, adOpenDynamic, adLockOptimistic
    sSqlQuery = " SELECT "
    sSqlQuery = " WHERE "
    sSqlQuery = " ORDER BY "
End Sub

Public Function GetNextUID() As Variant
    Dim rs_14 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_14 = New ADODB.Recordset
    rs_14.AddNew
    rs_14!uid = 0
    rs_14!uid = Val(0!uid)
    rs_14.Update
    rs_14.Close
    sSqlQuery = "select uid from uid"
End Function

Public Function GetNextUID_Con() As Variant
    Dim rs_14 As ADODB.Recordset
    Set rs_14 = New ADODB.Recordset
    rs_14.Open "select uid from uid", gCon, adOpenDynamic, adLockOptimistic
    If rs_14.RecordCount <= 0 Then
        rs_14.AddNew
        rs_14!uid = 0
        rs_14.Update
        rs_14.Requery
    End If
    rs_14!uid = Val(rs_14!uid)
    rs_14.Update
    rs_14.Close
End Function

Private Sub Proc_00719ab0(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
End Sub

Private Sub Proc_00719be0(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant)
    Dim sVar_2c As String
    On Error GoTo ErrHandler
    Do
        If Len(Trim(" " & mField_c)) > pArg2 Then
            If "" <> "" Then
                If "" <= pArg3 Then
                    sVar_2c = Trim(" " & mField_c)
                End If
            End If
        End If
    Loop
    Exit Sub
ErrHandler:
    Call Error_Log("MainModule", "Proc_00719be0", Err.Number, Err.Description)
End Sub

Private Sub PrintReport_719fe0(ByRef pArg1 As Variant)
    Dim vVar_70 As Variant
    pArg1.Value = vVar_70
    pArg1.SelectionFormula = pArg1.Value
    pArg1.Value = vVar_70
    MsgBox "Now Save The Report on Your Computer", 64, "Message..."
End Sub

Public Sub ExportGridToExcel()
    On Error GoTo ErrHandler
    MsgBox "Now Save The Report on Your Computer", 64, "Message..."
    Exit Sub
ErrHandler:
    Call Error_Log("MainModule", "ExportGridToExcel", Err.Number, Err.Description)
End Sub

Private Sub Proc_0071ba20(ByRef pArg1 As Variant)
    On Error Resume Next
    If pArg1.RecordCount > 0 Then
        pArg1.MoveFirst
    End If
    Do
        pArg1.MoveNext
    Loop
    MsgBox "Now Save The Report on Your Computer", 64, "Message..."
End Sub

Private Sub Proc_0071ce80()
    Call Proc_00711b20()
End Sub
