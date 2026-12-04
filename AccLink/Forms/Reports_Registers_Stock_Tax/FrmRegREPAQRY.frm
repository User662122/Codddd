VERSION 5.00
Begin VB.Form FrmRegREPAQRY
   Caption         =   "FrmRegREPAQRY"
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
Attribute VB_Name = "FrmRegREPAQRY"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmRegREPAQRY (Forms/Reports_Registers_Stock_Tax/FrmRegREPAQRY.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 10)
' =============================================================================

Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f4 As Variant
Private mField_30 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_76 As Variant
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

Private Sub Proc_015b3040()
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

Private Sub Proc_015b3f00()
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

Private Sub QueryData_15b49b0()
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

Private Sub DeleteRecord_15b4d30()
    gCon.Execute "Delete from TmpSelectionItem"
    gCon.Execute "Delete from TmpSelectionCat"
    gCon.Execute "Delete from TmpSelectionAgent"
    gCon.Execute "delete from tmpprn1"
    mField_5c = 65535
    mField_74 = 1
    Do
        If gVar_18935e0 <= gVar_18935e0 Then
            If ctl_35c.Value <> "Y" Then
                gCon.Execute "Insert into tmpprn1(Tran_Type) values('" & Format(ctl_35c.Value, "O") & "')"
            End If
            mField_74 = 1
        End If
    Loop
    If mField_5c <> 0 Then
        MsgBox "Please Select Book", 64, "Selection Pending"
    End If
    If dtp_340.Value <> "" Then
        MsgBox "Please Select Option From Combo", 64, "Selection Pending"
    End If
    mField_54 = gDefaultTranType
End Sub

Private Sub DeleteRecord_15b7930()
    Dim rs_28 As ADODB.Recordset
    Dim sSqlQuery As String
    Call Proc_00703b80()
    mField_68 = gDefaultTranType
    gCon.Execute "Delete from TmpSelectionAcc"
    Set rs_28 = New ADODB.Recordset
    rs_28.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    ctl_35c.WindowTitle = 1
    ctl_35c.Value = "ALL BOOK"
    ctl_35c.WindowTitle = 1
    mField_76 = 1
    Do
        If rs_28!bt <> "" Then
            ctl_35c.WindowTitle = ctl_35c.WindowTitle
            ctl_35c.Value = rs_28!bt
            If "SL" = rs_28!bt Then
                ctl_35c.Value = "SALES"
            End If
            If "PU" = rs_28!bt Then
                ctl_35c.Value = "PURCHASE"
            End If
            If "RE" = rs_28!bt Then
                ctl_35c.Value = "RECEIPT"
            End If
            If "PA" = rs_28!bt Then
                ctl_35c.Value = "PAYMENT"
            End If
            If "JV" = rs_28!bt Then
                ctl_35c.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_28!bt Then
                ctl_35c.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_28!bt Then
                ctl_35c.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_28!bt Then
                ctl_35c.Value = "CASH/BANK"
            End If
            ctl_35c.WindowTitle = ctl_35c.WindowTitle
            ctl_35c.Value = rs_28!bt
            ctl_35c.Value = ("     " + rs_28!Name)
        Else
            ctl_35c.WindowTitle = ctl_35c.Value
            ctl_35c.Value = rs_28!bt
            ctl_35c.Value = ("     " + rs_28!Name)
        End If
        ctl_35c.Value = rs_28!tran_type
        rs_28.MoveNext
        mField_76 = rs_28
    Loop
    ctl_35c.Value = 0
    ctl_35c.Value = 3525
    ctl_35c.Value = 0
    sSqlQuery = "Select * from trantype "
    sSqlQuery = "where bt = '"
    sSqlQuery = "order by bt,name"
End Sub

Public Sub Chng_Query()
    Dim rs_34 As ADODB.Recordset
    Dim sVar_18 As String
    sVar_18 = gVar_18935bc
    Set rs_34 = New ADODB.Recordset
    If "" = Trim(dtp_344.Value) Then
        rs_34.Open "Select * from MyReports where Type='" & gVar_18935bc & "' AND TRIM(REP1) ='" & _
            Trim(dtp_340.Value) & "' and trim(rep2) = '-' and trim(CheckPara) = '" & gVar_1893230 & _
            "' ", gCon, adOpenDynamic, adLockOptimistic
    Else
        rs_34.Open "Select * from MyReports where Type='" & gVar_18935bc & "' AND TRIM(REP1) ='" & _
            Trim(dtp_340.Value) & "' AND TRIM(REP2) ='" & Trim(dtp_344.Value) & "' and trim(CheckPara) = '" & _
            gVar_1893230 & "' ", gCon, adOpenDynamic, adLockOptimistic
    End If
    If Not (rs_34.RecordCount) Then
    Else
        MsgBox "Query Not Define", 0, "Accurate Computer"
    End If
End Sub
