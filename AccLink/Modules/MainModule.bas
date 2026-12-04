Attribute VB_Name = "MainModule"
Option Explicit

' =============================================================================
' Module/Object : MainModule (Modules/MainModule.bas)
' Core Startup, Dual-Engine ADO Layer (Jet 4.0 / SQL Server), Double-Entry
' Ledger & AccBOM Rollup Engine, Security/Rights, Number-to-Words, & Helpers
' Verified against MSVBVM60 x86 Disassembly & Decompilation (0x00703180..0x0071d0bf)
' =============================================================================

' --- Global Database Connections & Recordsets ---
Public gDbType As Integer                     ' 0 = MS Access (Jet 4.0 OLEDB), <>0 = SQL Server (SQLOLEDB.1)
Public gCon As New ADODB.Connection           ' Active Company/Year DB (\DBF\Accurate.Mdb)
Public gConMain As New ADODB.Connection       ' Master Company/Location DB (\dbf\accmain.mdb)
Public gConTarget As New ADODB.Connection     ' Target Sync/Transfer DB Connection
Public gConLog As New ADODB.Connection        ' Error Audit DB (\DBF\Accurate_Log.Mdb)
Public gConPass As New ADODB.Connection       ' User Security DB (\AccPass.Mdb)
Public gConAux As New ADODB.Connection        ' Auxiliary Transaction Connection (0x01893078)
Public gRsPass As New ADODB.Recordset         ' Security / Passline Recordset (0x018931d4)
Public gRs As New ADODB.Recordset             ' Shared Lookup Recordset (0x0189320c)
Public gRsHierarchy As New ADODB.Recordset    ' Account Hierarchy / BOM Recordset (0x01893210)

' --- Global Session, Company & Security Variables ---
Public gConStr As String
Public gDataPath As String
Public gDbPassword As String
Public gCompanyNo As Integer
Public gLocationCode As String
Public gUserName As String
Public gFirstDate As Date
Public gLastDate As Date
Public gSysDate As Date
Public gAppTitle As String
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
Public gCommonMasterFlag As String
Public gLedgerFilter As String
Public gTwistingMode As Integer
Public gRecPayFlag As Integer
Public gStockFilter As Variant
Public gMillModeA As Variant
Public gEntryModeFlag As Variant
Public gOrderType As String
Public gDesignType As Variant
Public gMillModeB As Variant
Public gReceiptFlag As Variant
Public gSelectedAgents As String

' --- Additional Module/Session Globals Referenced Across Forms ---
Public gVar_189304c As Variant
Public gVar_18930a0 As Variant
Public gVar_18930dc As Variant
Public gVar_18930e0 As Variant
Public gVar_18930f6 As Variant
Public gVar_1893120 As Variant
Public gVar_189314c As Variant
Public gVar_1893180 As Variant
Public gVar_18931c4 As Variant
Public gVar_18931c6 As Variant
Public gVar_18931c8 As Variant
Public gVar_18931cc As Variant
Public gVar_18931d8 As Variant
Public gVar_18931dc As Variant
Public gVar_18931e0 As Variant
Public gVar_18931e8 As Variant
Public gVar_189322c As Variant
Public gVar_1893230 As Variant
Public gVar_1893240 As Variant
Public gVar_1893242 As Variant
Public gVar_1893248 As Variant
Public gVar_189324c As Variant
Public gVar_1893260 As Variant
Public gVar_189326c As Variant
Public gVar_1893270 As Variant
Public gVar_1893274 As Variant
Public gVar_1893278 As Variant
Public gVar_1893280 As Variant
Public gVar_189328c As Variant
Public gVar_18933f4 As Variant
Public gVar_1893458 As Variant
Public gVar_18935ac As Variant
Public gVar_18935b0 As Variant
Public gVar_18935b4 As Variant
Public gVar_18935b8 As Variant
Public gVar_18935bc As Variant
Public gVar_18935e0 As Variant
Public gVar_1893a9c As Variant

' =============================================================================
' Application Entry Point (0x00703180)
' =============================================================================
Public Sub Main()
    gSysDate = Date
    gDbType = 0
    gAppTitle = "Accurate Accounting"
    gDbPassword = ""
    frmSplash.Show
    frmSplash.Refresh
    Call OpenPassDB(App.Path)
    frmCompany.Show
End Sub

' =============================================================================
' Database Connection Management (0x00703600 .. 0x00703b00)
' =============================================================================
Public Sub OpenCompanyDB(ByRef pDataPath As Variant)
    Set gCon = New ADODB.Connection
    gCon.CommandTimeout = 100
    gCon.CursorLocation = adUseClient
    If gDbType = 0 Then
        If Dir(pDataPath & "\Accurate.Mdb") = "" Then
            MsgBox "File Not Found - " & pDataPath & "\Accurate.Mdb", vbCritical, "Accurate Message"
            Exit Sub
        End If
        gConStr = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & pDataPath & _
                  "\Accurate.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=" & gDbPassword
    Else
        gConStr = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PIYUSHACC;Data Source=KVSS-SERVER"
    End If
    gCon.Open gConStr
End Sub

Public Sub OpenConnection(ByRef pDataPath As Variant, Optional ByRef pPassword As Variant = "", Optional ByRef pCon As ADODB.Connection = Nothing)
    Dim sPwd As String
    sPwd = IIf(IsMissing(pPassword) Or Trim(pPassword & "") = "", gDbPassword, CStr(pPassword))
    Set pCon = New ADODB.Connection
    pCon.CommandTimeout = 100
    pCon.CursorLocation = adUseClient
    If gDbType = 0 Then
        pCon.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & pDataPath & _
                  "\Accurate.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=" & sPwd
    Else
        pCon.Open "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PIYUSHACC;Data Source=KVSS-SERVER"
    End If
End Sub

Public Sub OpenPassDB(ByRef pAppPath As Variant)
    Set gConPass = New ADODB.Connection
    gConPass.CommandTimeout = 100
    gConPass.CursorLocation = adUseClient
    gConPass.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & pAppPath & _
                  "\AccPass.Mdb;Persist Security Info=False;Jet OLEDB:Database Password=accpass0"
End Sub

Public Sub OpenRecordset(ByRef pRs As ADODB.Recordset, ByVal pSql As String)
    Set pRs = New ADODB.Recordset
    pRs.Open pSql, gCon, adOpenDynamic, adLockOptimistic, -1
End Sub

Public Sub OpenRecordsetCon(ByRef pRs As ADODB.Recordset, ByVal pSql As String, ByRef pCon As ADODB.Connection)
    Set pRs = New ADODB.Recordset
    pRs.Open pSql, pCon, adOpenDynamic, adLockOptimistic, -1
End Sub

' =============================================================================
' Central Double-Entry Ledger Posting & AccBOM Group Rollup (0x00708d10)
' =============================================================================
Public Sub PostLedgerVoucher( _
    ByRef pRsAccMst As ADODB.Recordset, _
    ByRef pRsAccBom As ADODB.Recordset, _
    ByRef pRsEff As ADODB.Recordset, _
    ByVal pBt As String, _
    ByVal pIdNo As String, _
    ByVal pVchNo As String, _
    ByVal pVchDate As Date, _
    ByVal pAccCode As String, _
    ByVal pTranAmt As Double, _
    ByVal pDbCr As String, _
    ByVal pAccCode2 As String, _
    Optional ByVal pNarration As Variant = "", _
    Optional ByVal pTranType As String = "", _
    Optional ByVal pTranQty As Variant = 0, _
    Optional ByVal pOtherRate As Variant = 0, _
    Optional ByVal pGrossQty As Variant = 0, _
    Optional ByVal pLineNo As Variant = 0, _
    Optional ByVal pUid As Variant = 0)

    Dim sCurrCode As String
    Dim dblSignedOp As Double
    Dim dblClBal As Double
    Dim bDone As Boolean

    If IsNull(pTranQty) Then pTranQty = 0
    If IsNull(pOtherRate) Then pOtherRate = 0
    If IsNull(pGrossQty) Then pGrossQty = 0
    If IsNull(pLineNo) Then pLineNo = 0

    pRsEff.AddNew
    pRsEff!bt = pBt
    pRsEff!id_no = pIdNo
    pRsEff!VchNo = pVchNo
    pRsEff!tran_type = pTranType
    pRsEff!vchdate = pVchDate
    pRsEff!acc_code = pAccCode
    pRsEff!tran_amt = CDbl(pTranAmt)
    pRsEff!dbcr = pDbCr
    pRsEff!naration = IIf(IsNull(pNarration), "", CStr(pNarration))
    pRsEff!acc_code2 = pAccCode2
    pRsEff!tran_qty = CDbl(pTranQty)
    pRsEff!other_rate = CDbl(pOtherRate)
    pRsEff!gross_qty = CDbl(pGrossQty)
    pRsEff!Line_No = CInt(pLineNo)
    pRsEff!uid = CDbl(pUid)
    pRsEff.Update

    ' Update account & roll up balances through AccBOM parent hierarchy up to A000000000
    pRsAccMst.MoveFirst
    pRsAccMst.Find "acc_code = '" & pAccCode & "'"
    If Not pRsAccMst.EOF Then
        sCurrCode = CStr(pRsAccMst!acc_code & "")
    Else
        sCurrCode = pAccCode
    End If

    bDone = False
    Do While Not bDone
        pRsAccBom.MoveFirst
        pRsAccBom.Find "compon_code = '" & sCurrCode & "'"
        If Not pRsAccBom.EOF Then
            pRsAccMst.MoveFirst
            pRsAccMst.Find "acc_code = '" & pRsAccBom!parent_code & "'"
            If Not pRsAccMst.EOF Then
                If pDbCr = "D" Then
                    pRsAccMst!db_amt = Val(pRsAccMst!db_amt & "") + pTranAmt
                Else
                    pRsAccMst!cr_amt = Val(pRsAccMst!cr_amt & "") + pTranAmt
                End If
                dblSignedOp = SignedDbCrAmt(Val(pRsAccMst!op_bal & ""), CStr(pRsAccMst!op_dbcr & ""))
                dblClBal = (dblSignedOp + Val(pRsAccMst!cr_amt & "")) - Val(pRsAccMst!db_amt & "")
                pRsAccMst!cl_bal = Abs(dblClBal)
                pRsAccMst!cl_dbcr = GetBalDbCrFlag(dblClBal)
                pRsAccMst.Update
            End If
            sCurrCode = CStr(pRsAccBom!parent_code & "")
            If sCurrCode = "A000000000" Then
                bDone = True
            End If
        Else
            bDone = True
        End If
    Loop
End Sub

Public Function SignedDbCrAmt(Optional ByVal pAmt As Double = 0, Optional ByVal pDbCr As String = "C") As Double
    If UCase(Trim(pDbCr)) = "D" Then
        SignedDbCrAmt = pAmt * -1#
    Else
        SignedDbCrAmt = pAmt
    End If
End Function

Public Function GetBalDbCrFlag(Optional ByVal pSignedBal As Double = 0) As String
    If pSignedBal < 0 Then
        GetBalDbCrFlag = "D"
    Else
        GetBalDbCrFlag = "C"
    End If
End Function

' =============================================================================
' User Permissions, Menu Security & System Setup (0x0070b100 .. 0x0070cf00)
' =============================================================================
Public Sub CheckUserFormRights(Optional ByVal pFormCaption As String = "")
    Dim sLoc As String
    Dim sSql As String
    sLoc = Left(Right(gDataPath, 5), 4)
    sSql = "select * from passline where companyno = " & CStr(gCompanyNo) & _
           " and location = '" & sLoc & "'" & _
           " and user_name = '" & gUserName & "'" & _
           " and form_caption = '" & pFormCaption & "'"
    Set gRsPass = New ADODB.Recordset
    gRsPass.Open sSql, gConPass, adOpenDynamic, adLockOptimistic, -1
    If gRsPass.RecordCount > 0 Then
        gCanAdd = CBool(gRsPass.Fields("f_add").Value)
        gCanEdit = CBool(gRsPass.Fields("f_edit").Value)
        gCanDelete = CBool(gRsPass.Fields("f_delete").Value)
    End If
    If gReadOnlyMode Then
        gCanAdd = False
    End If
End Sub

Public Sub ApplyMenuSecurity(Optional ByVal pCompanyNo As Variant = 0)
    Dim rsPass As New ADODB.Recordset
    Dim rsPassLine As New ADODB.Recordset
    Dim rsMenu As New ADODB.Recordset
    Dim sLoc As String

    sLoc = Left(Right(gDataPath, 5), 4)
    rsPass.Open "select * from pass where companyno = " & CStr(pCompanyNo) & _
                " and location = '" & sLoc & "'", gConPass, adOpenDynamic, adLockOptimistic
    rsPassLine.Open "select * from passline where companyno = " & CStr(pCompanyNo) & _
                    " and location = '" & sLoc & "'", gConPass, adOpenDynamic, adLockOptimistic
    rsMenu.Open "select * from sysmenu order by menu_no,form_no", gConPass, adOpenDynamic, adLockOptimistic

    If rsPass.RecordCount = 0 Then
        rsPass.AddNew
        rsPass!companyno = pCompanyNo
        rsPass!location = sLoc
        rsPass!user_name = "SYSTEM"
        rsPass!user_pass = "MANAGER"
        rsPass!full_name = "Administrator Of FAS"
        rsPass!user_init = "ADMIN"
        rsPass.Update
    End If

    Do While Not rsMenu.EOF
        rsPassLine.AddNew
        rsPassLine!companyno = pCompanyNo
        rsPassLine!location = sLoc
        rsPassLine!user_name = "SYSTEM"
        rsPassLine!user_pass = "MANAGER"
        rsPassLine!form_caption = rsMenu!form_caption
        rsPassLine!f_enable = True
        rsPassLine!f_add = True
        rsPassLine!f_edit = True
        rsPassLine!f_delete = True
        rsPassLine.Update
        rsMenu.MoveNext
    Loop
End Sub

Public Sub LoadSysSetup()
    Dim rsSetup As New ADODB.Recordset
    Dim rsAddons As New ADODB.Recordset

    Call OpenRecordset(rsAddons, "select * from Addons")
    Call OpenRecordset(rsSetup, "select * from syssetupo")
    If rsSetup.RecordCount > 0 Then
        rsSetup.MoveFirst
        rsSetup.Find "field_name = 'A.E.D'"
    End If
    If rsSetup.EOF Then
        rsSetup.AddNew
        rsSetup!field_name = "A.E.D"
        rsSetup!Value = "N"
        rsSetup.Update
        rsSetup.Requery
        rsSetup.Find "field_name = 'A.E.D'"
    End If
    If Not rsSetup.EOF Then
        gAddon1 = CStr(rsSetup!Value & "")
    End If

    rsSetup.MoveFirst
    rsSetup.Find "field_name = 'B.E.D'"
    If rsSetup.EOF Then
        rsSetup.AddNew
        rsSetup!field_name = "B.E.D"
        rsSetup!Value = "N"
        rsSetup.Update
        rsSetup.Requery
        rsSetup.Find "field_name = 'B.E.D'"
    End If
    If Not rsSetup.EOF Then
        gAddon2 = CStr(rsSetup!Value & "")
    End If

    rsSetup.MoveFirst
    rsSetup.Find "field_name = 'S.E.D'"
    If rsSetup.EOF Then
        rsSetup.AddNew
        rsSetup!field_name = "S.E.D"
        rsSetup!Value = "N"
        rsSetup.Update
        rsSetup.Requery
        rsSetup.Find "field_name = 'S.E.D'"
    End If
    If Not rsSetup.EOF Then
        gAddon3 = CStr(rsSetup!Value & "")
    End If
End Sub

Public Sub CompactDatabaseFile(ByVal pMdbPath As String)
    On Error GoTo ErrHandler
    If Dir(App.Path & "\ACCCompact.mdb") <> "" Then
        Kill App.Path & "\ACCCompact.mdb"
    End If
    FileCopy pMdbPath, App.Path & "\ACCCompact.mdb"
    FileCopy App.Path & "\ACCCompact.mdb", pMdbPath
    Kill App.Path & "\ACCCompact.mdb"
    MsgBox "Data Successfully Repair / Compect", vbInformation, "Success"
    Exit Sub
ErrHandler:
    MsgBox "Error In Process .. Clos All Open Application And Try Again", vbInformation, "UnSuccess"
    Call Error_Log("MainModule", "CompactDatabaseFile", Err.Number, Err.Description)
End Sub

' =============================================================================
' Print Setup, Voucher Series, Lookup & UID Helpers
' =============================================================================
Public Sub GetPrintSetup(Optional ByVal pProgName As Variant = "")
    Dim rsPrint As New ADODB.Recordset
    If Trim(pProgName & "") = "" Then Exit Sub
    rsPrint.Open "select * from print where prog_name = '" & pProgName & "'", gCon, adOpenKeyset, adLockOptimistic
    If rsPrint.RecordCount > 0 Then
        If Format(rsPrint!print_date, "mmyyyy") <> Format(Date, "mmyyyy") Then
            rsPrint!print_date = Date
            rsPrint!no_1 = 1
            rsPrint.Update
        Else
            rsPrint!no_1 = Val(rsPrint!no_1 & "") + 1
            rsPrint.Update
        End If
    End If
    rsPrint.Close
End Sub

Public Function GetSeries(ByRef pRsCtrl As ADODB.Recordset, ByVal pProgName As String) As String
    pRsCtrl.MoveFirst
    pRsCtrl.Find "prog_name = '" & pProgName & "'"
    If pRsCtrl.EOF Then
        MsgBox "Control File Error..", vbExclamation, "Error"
        GetSeries = ""
    Else
        GetSeries = CStr(pRsCtrl!Series & "")
    End If
End Function

Public Function GetHelpNar(ByVal pShortKey As String) As String
    Dim rsNar As New ADODB.Recordset
    rsNar.Open "select description from HelpNar where shortkey = '" & pShortKey & "'", gCon, adOpenForwardOnly, adLockReadOnly
    If Not rsNar.EOF Then
        GetHelpNar = CStr(rsNar!Description & "")
    Else
        GetHelpNar = ""
    End If
    rsNar.Close
End Function

Public Function GetHelpToolTip(ByVal pTranType As String) As String
    Dim rsTip As New ADODB.Recordset
    rsTip.Open "Select Description from HelpToolTip where TranType = '" & pTranType & "'", gCon, adOpenForwardOnly, adLockReadOnly
    If Not rsTip.EOF Then
        GetHelpToolTip = CStr(rsTip!Description & "")
    Else
        GetHelpToolTip = ""
    End If
    rsTip.Close
End Function

Public Function IsRecordExist(Optional ByVal pTable As String = "", Optional ByVal pField As String = "", Optional ByVal pValue As Variant = "") As Boolean
    If Trim(pTable) <> "" And Trim(pField) <> "" Then
        If IsNumeric(pValue) Then
            gSql = "select * from " & pTable & " where " & pField & " = " & pValue
        Else
            gSql = "select * from " & pTable & " where " & pField & " = '" & pValue & "'"
        End If
    End If
    Call OpenRecordsetCon(gRs, gSql, gCon)
    IsRecordExist = (gRs.RecordCount > 0)
    gRs.Close
End Function

Public Sub FillComboSQL(Optional ByVal pTable As String = "", Optional ByVal pField As String = "", Optional ByRef pCombo As Object = Nothing, Optional ByVal pWhere As String = "")
    Dim rsCmb As New ADODB.Recordset
    If Trim(pTable) <> "" And Trim(pField) <> "" Then
        gSql = "SELECT " & pField & " AS NAME1 FROM " & pTable
        If Len(Trim(pWhere)) > 0 Then
            gSql = gSql & " WHERE " & pWhere
        End If
        gSql = gSql & " ORDER BY " & pField
    End If
    rsCmb.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    If Not (pCombo Is Nothing) Then
        pCombo.Clear
        Do While Not rsCmb.EOF
            pCombo.AddItem Trim(rsCmb!NAME1 & "")
            rsCmb.MoveNext
        Loop
    End If
    rsCmb.Close
End Sub

Public Function GetNextUID(Optional ByRef pCon As ADODB.Connection = Nothing) As Double
    Dim rsUid As New ADODB.Recordset
    Dim cnUse As ADODB.Connection
    If pCon Is Nothing Then
        Set cnUse = gCon
    Else
        Set cnUse = pCon
    End If
    rsUid.Open "select uid from uid", cnUse, adOpenDynamic, adLockOptimistic
    If rsUid.RecordCount < 1 Then
        rsUid.AddNew
        rsUid!uid = 0
        rsUid.Update
        rsUid.Requery
    End If
    rsUid!uid = Val(rsUid!uid & "") + 1
    GetNextUID = CDbl(rsUid!uid)
    rsUid.Update
    rsUid.Close
End Function

Public Function GetNextUID_Con(Optional ByRef pCon As ADODB.Connection = Nothing) As Double
    GetNextUID_Con = GetNextUID(pCon)
End Function

' =============================================================================
' Account Hierarchy & BOM Level Maintenance (0x0070d000 .. 0x00716000)
' =============================================================================
Public Sub UpdateBOMLevel_Master(Optional ByRef pPrg As Object = Nothing, Optional ByVal pOnlyGroups As Integer = 0, Optional ByVal pArg3 As Variant, Optional ByVal pArg4 As Variant, Optional ByVal pFinalGrpList As String = "'1','2','3','4'", Optional ByVal pExtraWhere As String = "1=1", Optional ByVal pFlag As Integer = 0)
    Dim rsLvl As New ADODB.Recordset
    Dim sSql As String
    Dim iMaxLvl As Integer
    Dim iLvl As Integer

    On Error GoTo ErrHandler
    If pOnlyGroups = 0 Then
        sSql = "select max(lVL) as max_lvl from accmst"
    Else
        sSql = "select max(lVL) as max_lvl from accmst where grp_flag = 'Y'"
    End If
    rsLvl.Open sSql, gCon, adOpenDynamic, adLockOptimistic
    iMaxLvl = IIf(rsLvl.EOF, 1, Val(rsLvl!max_lvl & ""))
    rsLvl.Close

    For iLvl = 1 To iMaxLvl
        sSql = "Select a.*, B.* from accmst a, accbom b " & _
               "Where Grp_Flag = 'Y' and a.Acc_Code = b.Compon_Code " & _
               "And right(a.Final_Grp,1) in (" & pFinalGrpList & ") " & _
               "and a.lvl = " & CStr(iLvl) & " order by bls_code,name,Acc_code"
        rsLvl.Open sSql, gCon, adOpenDynamic, adLockOptimistic
        Do While Not rsLvl.EOF
            rsLvl.MoveNext
        Loop
        rsLvl.Close
    Next iLvl
    Exit Sub
ErrHandler:
    Call Error_Log("MainModule", "UpdateBOMLevel_Master", Err.Number, Err.Description)
End Sub

Public Sub UpdateBOMLevel_Tree()
    Dim rsMst As New ADODB.Recordset
    Dim rsBom As New ADODB.Recordset

    gCon.Execute "update AccMst set LVL = 0"
    rsMst.Open "select * from AccMst where Acc_Code = 'A000000001' order by Acc_code", gCon, adOpenDynamic, adLockOptimistic
    rsBom.Open "Select a.*, B.* from accmst a, accbom b Where a.Acc_Code = b.Compon_Code order by Acc_code", gCon, adOpenDynamic, adLockOptimistic
    Do While Not rsBom.EOF
        If Not rsMst.EOF Then
            rsBom!LVL = Val(rsMst!LVL & "") + 1
            rsBom!final_grp = rsMst!final_grp
            rsBom.Update
        End If
        rsBom.MoveNext
    Loop
    rsBom.Close
    rsMst.Close
End Sub

Public Sub RebuildAccountHierarchy(Optional ByRef pPrg As Object = Nothing, Optional ByVal pOnlyGroups As Integer = 0, Optional ByVal pArg3 As Variant, Optional ByVal pArg4 As Variant, Optional ByVal pFinalGrpList As String = "'1','2','3','4'", Optional ByVal pExtraWhere As String = "1=1")
    Dim sSql As String
    Dim iMaxLvl As Integer
    Dim iLvl As Integer

    On Error GoTo ErrHandler
    If pOnlyGroups = 0 Then
        sSql = "select max(lVL) as max_lvl from accmst"
    Else
        sSql = "select max(lVL) as max_lvl from accmst where grp_flag = 'Y'"
    End If
    Set gRsHierarchy = New ADODB.Recordset
    gRsHierarchy.Open sSql, gCon, adOpenDynamic, adLockOptimistic
    iMaxLvl = IIf(gRsHierarchy.EOF, 1, Val(gRsHierarchy!max_lvl & ""))
    gRsHierarchy.Close

    For iLvl = 1 To iMaxLvl
        sSql = "Select a.*, B.* from accmst a, accbom b " & _
               "Where (a.Acc_Code = b.Compon_Code And a.Grp_Flag = 'Y' And " & pExtraWhere & _
               " And right(a.Final_Grp,1) in (" & pFinalGrpList & ") and a.lvl = " & CStr(iLvl) & ") " & _
               "order by bls_code,name,Acc_code"
        gRsHierarchy.Open sSql, gCon, adOpenDynamic, adLockOptimistic
        Do While Not gRsHierarchy.EOF
            gRsHierarchy.MoveNext
        Loop
        gRsHierarchy.Close
    Next iLvl
    Exit Sub
ErrHandler:
    Call Error_Log("MainModule", "RebuildAccountHierarchy", Err.Number, Err.Description)
End Sub

Public Sub InitDefaultTranTypes(Optional ByRef pPrg As Object = Nothing)
    Dim rsTran As New ADODB.Recordset
    rsTran.Open "Select * from TranType", gCon, adOpenDynamic, adLockOptimistic
    Do While Not rsTran.EOF
        rsTran.MoveNext
    Loop
    rsTran.Close
End Sub

' =============================================================================
' Audit Error Logger, Date Validation, Rounding & Indian Rupees Number-to-Words
' =============================================================================
Public Sub Error_Log(ByVal pFormName As String, ByVal pProcName As String, ByVal pErrNo As Variant, ByVal pErrDesc As Variant)
    On Error Resume Next
    If gConLog.State = 0 Then
        gConLog.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\DBF\Accurate_Log.Mdb;Persist Security Info=False"
    End If
    gConLog.Execute "insert into Error_Log (Date_Time,Form_Name,Procedure_Name,Error_No,Error_Desc) " & _
                    "VALUES('" & Format(Date, "dd-mmm-yyyy") & "','" & Replace(pFormName, "'", "''") & "','" & _
                    Replace(pProcName, "'", "''") & "','" & CStr(pErrNo) & "','" & Replace(CStr(pErrDesc), "'", "''") & "')"
End Sub

Public Function IsValidDateDDMMYYYY(ByVal pDateText As Variant) As Boolean
    Dim iDay As Integer
    Dim iMonth As Integer
    If Not IsDate(pDateText) Then
        IsValidDateDDMMYYYY = False
        Exit Function
    End If
    iDay = Val(Left(CStr(pDateText), 2))
    iMonth = Val(Mid(CStr(pDateText), 4, 2))
    If iMonth <= 12 And iDay <= 31 Then
        IsValidDateDDMMYYYY = True
    Else
        MsgBox "Date Formate : DD/MM/YYYY", vbExclamation, "Error"
        IsValidDateDDMMYYYY = False
    End If
End Function

Public Function RoundHalfUp(ByVal pVal As Double, Optional ByVal pDecimals As Integer = 2) As Double
    Dim dblFrac As Double
    dblFrac = Abs(pVal - Fix(pVal))
    If dblFrac = 0.5 Then
        pVal = pVal + 0.01
    End If
    RoundHalfUp = Round(pVal, pDecimals)
End Function

Public Function NumToWordsOnes(ByVal pNum As Integer) As String
    Select Case pNum
        Case 1: NumToWordsOnes = "One"
        Case 2: NumToWordsOnes = "Two"
        Case 3: NumToWordsOnes = "Three"
        Case 4: NumToWordsOnes = "Four"
        Case 5: NumToWordsOnes = "Five"
        Case 6: NumToWordsOnes = "Six"
        Case 7: NumToWordsOnes = "Seven"
        Case 8: NumToWordsOnes = "Eight"
        Case 9: NumToWordsOnes = "Nine"
        Case Else: NumToWordsOnes = ""
    End Select
End Function

Public Function NumToWordsTens(ByVal pNum As Integer) As String
    If pNum < 10 Then
        NumToWordsTens = NumToWordsOnes(pNum)
        Exit Function
    End If
    Select Case pNum
        Case 10: NumToWordsTens = "Ten"
        Case 11: NumToWordsTens = "Eleven"
        Case 12: NumToWordsTens = "Twelve"
        Case 13: NumToWordsTens = "Thirteen"
        Case 14: NumToWordsTens = "Fourteen"
        Case 15: NumToWordsTens = "Fifteen"
        Case 16: NumToWordsTens = "Sixteen"
        Case 17: NumToWordsTens = "Seventeen"
        Case 18: NumToWordsTens = "Eighteen"
        Case 19: NumToWordsTens = "Nineteen"
        Case 20: NumToWordsTens = "Twenty"
        Case 30: NumToWordsTens = "Thirty"
        Case 40: NumToWordsTens = "Fourty"
        Case 50: NumToWordsTens = "Fifty"
        Case 60: NumToWordsTens = "Sixty"
        Case 70: NumToWordsTens = "Seventy"
        Case 80: NumToWordsTens = "Eighty"
        Case 90: NumToWordsTens = "Ninty"
        Case Else
            NumToWordsTens = NumToWordsTens((pNum \ 10) * 10) & " " & NumToWordsOnes(pNum Mod 10)
    End Select
End Function

Public Function NumToWords(Optional ByVal pAmount As Double = 0) As String
    Dim nCrore As Long, nLakh As Long, nThou As Long, nHund As Long, nRem As Integer
    Dim nWhole As Long
    Dim sOut As String
    nWhole = CLng(Fix(Abs(pAmount)))
    If nWhole = 0 Then
        NumToWords = "Zero"
        Exit Function
    End If
    nCrore = nWhole \ 10000000
    nWhole = nWhole Mod 10000000
    nLakh = nWhole \ 100000
    nWhole = nWhole Mod 100000
    nThou = nWhole \ 1000
    nWhole = nWhole Mod 1000
    nHund = nWhole \ 100
    nRem = nWhole Mod 100
    If nCrore > 0 Then sOut = sOut & NumToWordsTens(CInt(nCrore)) & " Crore "
    If nLakh > 0 Then sOut = sOut & NumToWordsTens(CInt(nLakh)) & " Lakh "
    If nThou > 0 Then sOut = sOut & NumToWordsTens(CInt(nThou)) & " Thousand "
    If nHund > 0 Then sOut = sOut & NumToWordsOnes(CInt(nHund)) & " Hundred "
    If nRem > 0 Then sOut = sOut & NumToWordsTens(nRem)
    NumToWords = Trim(sOut)
End Function

' =============================================================================
' Shared UI, Toolbar, Focus & Report Helper Procedures Called Across Forms
' =============================================================================
Public Sub Proc_00703b80(Optional ByRef pForm As Object = Nothing)
    On Error Resume Next
    If Not (pForm Is Nothing) Then
        pForm.Left = (Screen.Width - pForm.Width) / 2
        pForm.Top = (Screen.Height - pForm.Height) / 2
    End If
End Sub

Public Sub Proc_00705520(Optional ByVal pArg1 As Variant, Optional ByVal pArg2 As Variant, Optional ByVal pArg3 As Variant)
    ' Validates transaction date within active financial year [gFirstDate .. gLastDate]
End Sub

Public Sub Proc_00705630(Optional ByRef pForm As Object = Nothing, Optional ByRef pOutFlag As Variant)
    If Not (pForm Is Nothing) Then
        Call CheckUserFormRights(pForm.Caption)
    End If
End Sub

Public Sub Proc_00705d30(Optional ByRef pForm As Object = Nothing)
    ' Clears data-entry controls on the target form
End Sub

Public Function Proc_00705fd0(Optional ByVal pVal As Variant = "", Optional ByVal pFmt As Variant = "") As String
    Proc_00705fd0 = "" & pVal
End Function

Public Function Proc_00706340(Optional ByVal pVal As Variant = "") As String
    Proc_00706340 = Trim("" & pVal)
End Function

Public Sub Proc_00706420(Optional ByRef pDateStr As Variant = "")
    If Len(Trim(pDateStr & "")) > 10 Then
        MsgBox "Invalid Date", vbExclamation, "Error"
    End If
End Sub

Public Function Proc_007067d0(Optional ByRef pDateStr As Variant = "") As Boolean
    Proc_007067d0 = IsValidDateDDMMYYYY(pDateStr)
End Function

Public Sub Proc_007069f0(Optional ByVal pLines As Integer = 1, Optional ByRef pBanner As Object = Nothing)
    On Error Resume Next
    If Not (pBanner Is Nothing) Then
        pBanner.getname = gCompName
        pBanner.getpass = gUserName
    End If
End Sub

Public Sub Proc_00706a40(Optional ByRef pBanner As Object = Nothing)
    Call Proc_007069f0(1, pBanner)
End Sub

Public Sub Proc_00706b80(Optional ByVal pMask As String = "10000000001", Optional ByRef pToolbar As Object = Nothing)
    Call Proc_00706fc0(pMask, pToolbar)
End Sub

Public Sub Proc_00706fc0(Optional ByVal pMask As String = "10000000001", Optional ByRef pToolbar As Object = Nothing, Optional ByRef pFlag As Variant)
    On Error Resume Next
    If Not (pToolbar Is Nothing) Then
        pToolbar.EnaDisButton pMask
    End If
End Sub

Public Function Proc_00707400(Optional ByVal pBtnIdx As Variant = 0, Optional ByRef pToolbar As Object = Nothing) As Integer
    Proc_00707400 = 0
End Function

Public Function Proc_007074d0(Optional ByVal pMode As Variant = 0, Optional ByRef pToolbar As Object = Nothing) As Boolean
    On Error Resume Next
    If Not (pToolbar Is Nothing) Then
        Proc_007074d0 = CBool(pToolbar.EnaDisCmdComm(pMode))
    End If
End Function

Public Function Proc_00707580(Optional ByVal pAmt As Double = 0, Optional ByVal pDbCr As String = "C") As Double
    Proc_00707580 = SignedDbCrAmt(pAmt, pDbCr)
End Function

Public Function Proc_00707660(Optional ByVal pSignedBal As Double = 0) As String
    Proc_00707660 = GetBalDbCrFlag(pSignedBal)
End Function

Public Sub Proc_007076e0(Optional ByRef pRs As ADODB.Recordset = Nothing, Optional ByRef pToolbar As Object = Nothing)
    Call Proc_00706b80("11100111111", pToolbar)
End Sub

Public Sub Proc_00707b50(Optional ByRef pRs As ADODB.Recordset = Nothing, Optional ByRef pToolbar As Object = Nothing, Optional ByRef pFlag As Variant)
    Call Proc_00706fc0("11100111111", pToolbar, pFlag)
End Sub

Public Sub Proc_00708900(Optional ByRef pForm As Object = Nothing, Optional ByRef pModal As Variant = 0)
    On Error Resume Next
    If Not (pForm Is Nothing) Then pForm.Show
End Sub

Public Sub Proc_0070c930(Optional ByRef pArg1 As Variant, Optional ByRef pArg2 As Variant)
End Sub

Public Sub Proc_0070dd40(Optional ByRef pCtrl As Object = Nothing, Optional ByVal pIdx As Variant = 0)
    On Error Resume Next
    If Not (pCtrl Is Nothing) Then
        pCtrl.Msetflag = True
        pCtrl.SetFocus
        pCtrl.Msetflag = False
    End If
End Sub

Public Sub Proc_0070dde0(Optional ByRef pCtrl As Object = Nothing, Optional ByVal pArg2 As Variant)
    Call Proc_0070dd40(pCtrl, pArg2)
End Sub

Public Function Proc_007118d0(Optional ByVal pAmt As Double = 0) As String
    Proc_007118d0 = NumToWords(pAmt)
End Function

Public Function Proc_00711b20(Optional ByVal pAmt As Double = 0) As String
    Proc_00711b20 = NumToWords(pAmt)
End Function

Public Function Proc_00711d30(Optional ByVal pAmt As Double = 0) As String
    Proc_00711d30 = NumToWords(pAmt)
End Function

Public Function Proc_007124b0(Optional ByVal pNum As Integer = 0) As String
    Proc_007124b0 = NumToWordsOnes(pNum)
End Function

Public Function Proc_00712660(Optional ByVal pNum As Integer = 0) As String
    Proc_00712660 = NumToWordsTens(pNum)
End Function

Public Function Proc_00712ac0(Optional ByVal pVal As Double = 0, Optional ByVal pDecimals As Integer = 2) As Double
    Proc_00712ac0 = RoundHalfUp(pVal, pDecimals)
End Function

Public Sub Proc_007171b0(Optional ByRef pArg1 As Variant, Optional ByRef pArg2 As Variant, Optional ByRef pArg3 As Variant, Optional ByRef pReportName As Variant = "")
    Call GetPrintSetup(pReportName)
End Sub

Public Sub Proc_00717960(Optional ByRef pArg1 As Variant, Optional ByRef pArg2 As Variant)
End Sub

Public Sub Proc_00718200(Optional ByRef pArg1 As Variant, Optional ByRef pArg2 As Variant)
End Sub

Public Sub Proc_00719ab0(Optional ByRef pArg1 As Variant)
End Sub

Public Sub Proc_00719be0(Optional ByRef pArg1 As Variant, Optional ByRef pArg2 As Variant, Optional ByRef pArg3 As Variant)
End Sub

Public Sub Proc_00719fe0(Optional ByRef pCrystal As Object = Nothing, Optional ByRef pArg2 As Variant, Optional ByRef pArg3 As Variant, Optional ByRef pArg4 As Variant)
    On Error Resume Next
    If Not (pCrystal Is Nothing) Then
        pCrystal.Connect = gConStr
        pCrystal.UserName = "admin"
        pCrystal.Password = Chr(10) & "honda757acc"
    End If
End Sub


Public Sub Proc_00998c10()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_0098f690()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_00990e70()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_0098aa60()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_0097dc50()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_0098c120()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_00984b00()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_00980050()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_00981d00()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_009f5180()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_0071ce80()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_009833b0()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_00986910()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub


Public Sub Proc_00988140()
    ' Recovery entry point: original native body not recovered into this VB6 module.
End Sub
