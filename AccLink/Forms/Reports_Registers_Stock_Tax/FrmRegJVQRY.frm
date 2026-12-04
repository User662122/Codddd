VERSION 5.00
Begin VB.Form FrmRegJVQRY
   Caption         =   "FrmRegJVQRY"
   Begin MSComctlLib.ListView lvw_300
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin MSComctlLib.ListView lvw_320
   End
   Begin MSComctlLib.ListView lvw_328
   End
   Begin MSComctlLib.ListView lvw_32c
   End
   Begin MSComctlLib.ListView lvw_330
   End
   Begin MSComctlLib.ListView lvw_334
   End
   Begin MSComctlLib.ListView lvw_338
   End
   Begin MSComctlLib.ListView lvw_33c
   End
   Begin MSComCtl2.DTPicker dtp_340
   End
   Begin MSComCtl2.DTPicker dtp_344
   End
End
Attribute VB_Name = "FrmRegJVQRY"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmRegJVQRY (Forms/Reports_Registers_Stock_Tax/FrmRegJVQRY.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f4 As Variant
Private mField_30 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_72 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_a0 As Variant
Private mField_a8 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_015a7c80()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim sVar_20 As String
    If dtp_340.Value = "PartyWise" Then
    Else
        If dtp_340.Value = "ItemWise" Then
            sVar_20 = 0
            sVar_1c = "Name"
            sVar_18 = "Item"
            Call FillComboSQL()
            Do
                If dtp_340.Value = "CatagoryWise" Then
                    sVar_20 = 0
                    sVar_1c = "Cat_Desc"
                    sVar_18 = "CatMast"
                    Call FillComboSQL()
                End If
            Loop
        End If
        If dtp_340.Value = "AgentWise" Then
            sVar_20 = 0
            sVar_1c = "Name"
            sVar_18 = "AgentMst"
            Call FillComboSQL()
        Else
        End If
    End If
End Sub

Private Sub Proc_015a8a60()
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim sVar_20 As String
    If "PartyWise" = Trim(dtp_344.Value) Then
    Else
        If "ItemWise" = Trim(dtp_344.Value) Then
            sVar_20 = 0
            sVar_1c = "Name"
            sVar_18 = "Item"
            Call FillComboSQL()
        Else
            If "AgentWise" = Trim(dtp_344.Value) Then
                sVar_20 = 0
                sVar_1c = "Name"
                sVar_18 = "AgentMst"
                Call FillComboSQL()
            Else
                If "CatagoryWise" = Trim(dtp_344.Value) Then
                    sVar_20 = 0
                    sVar_1c = "Cat_Desc"
                    sVar_18 = "CatMast"
                    Call FillComboSQL()
                Else
                End If
            End If
        End If
    End If
End Sub

Private Sub QueryData_15a9510()
    Dim sVar_18 As String
    If gVar_1893280 = "Purchase" Then
    Else
        If gVar_1893280 = "Sales" Then
            sVar_18 = "R"
        End If
    End If
    gCon.Execute "Update MyReports set flag = 'N'"
    gCon.Execute gReportWhere
End Sub

Private Sub DeleteRecord_15a9890()
    gCon.Execute "Delete from TmpSelectionItem"
    gCon.Execute "Delete from TmpSelectionCat"
    gCon.Execute "Delete from TmpSelectionAgent"
    gCon.Execute "delete from tmpprn1"
    mField_58 = 65535
    Do
        If ctl_360.Value <> "Y" Then
            gCon.Execute "Insert into tmpprn1(Tran_Type) values('" & Format(ctl_360.Value, "O") & "')"
        End If
    Loop
    If mField_58 <> 0 Then
        MsgBox "Please Select Book", 64, "Selection Pending"
    End If
    If dtp_340.Value <> "" Then
        MsgBox "Please Select Option From Combo", 64, "Selection Pending"
    End If
    mSql = gDefaultTranType
End Sub

Private Sub DeleteRecord_15ac2a0()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Call Proc_00703b80()
    mField_64 = gDefaultTranType
    gCon.Execute "Delete from TmpSelectionAcc"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    ctl_360.WindowTitle = 1
    ctl_360.Value = "ALL BOOK"
    ctl_360.WindowTitle = 1
    mField_70 = 1
    Do
        If rs_28!bt <> "" Then
            ctl_360.WindowTitle = ctl_360.WindowTitle
            ctl_360.Value = rs_28!bt
            If "SL" = rs_28!bt Then
                ctl_360.Value = "SALES"
            End If
            If "PU" = rs_28!bt Then
                ctl_360.Value = "PURCHASE"
            End If
            If "RE" = rs_28!bt Then
                ctl_360.Value = "RECEIPT"
            End If
            If "PA" = rs_28!bt Then
                ctl_360.Value = "PAYMENT"
            End If
            If "JV" = rs_28!bt Then
                ctl_360.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_28!bt Then
                ctl_360.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_28!bt Then
                ctl_360.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_28!bt Then
                ctl_360.Value = "CASH/BANK"
            End If
            ctl_360.WindowTitle = ctl_360.WindowTitle
            ctl_360.Value = rs_28!bt
            ctl_360.Value = ("     " + rs_28!Name)
        Else
            ctl_360.WindowTitle = ctl_360.Value
            ctl_360.Value = rs_28!bt
            ctl_360.Value = ("     " + rs_28!Name)
        End If
        ctl_360.Value = rs_28!tran_type
        rs_28.MoveNext
        mField_70 = rs_28
    Loop
    ctl_360.Value = 0
    ctl_360.Value = 3525
    ctl_360.Value = 0
    sSqlQuery = "Select * from trantype "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,name"
End Sub

Public Sub Chng_Query()
    Dim rs_24 As ADODB.Recordset
    Dim sVar_18 As String
    sVar_18 = "JV"
    Set rs_24 = New ADODB.Recordset
    If "" = Trim(dtp_344.Value) Then
        dtp_344.Value.Open "Select * from MyReports where Type='" & "JV" & "' AND TRIM(REP1) ='" & _
            Trim(dtp_340.Value) & "' and trim(rep2) = '-' and trim(CheckPara) = '" & gVar_1893230 & _
            "' ", gCon, adOpenDynamic, adLockOptimistic
    Else
        dtp_344.Value.Open "Select * from MyReports where Type='" & "JV" & "' AND TRIM(REP1) ='" & _
            Trim(dtp_340.Value) & "' AND TRIM(REP2) ='" & Trim(dtp_344.Value) & "' and trim(CheckPara) = '" & _
            gVar_1893230 & "' ", gCon, adOpenDynamic, adLockOptimistic
    End If
    If Not (dtp_344.Value.RecordCount) Then
    Else
        MsgBox "Query Not Define", 0, "Accurate Computer"
    End If
End Sub
