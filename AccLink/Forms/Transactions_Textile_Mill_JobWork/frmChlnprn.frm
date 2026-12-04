VERSION 5.00
Begin VB.Form frmChlnprn
   Caption         =   "frmChlnprn"
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmChlnprn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmChlnprn (Forms/Transactions_Textile_Mill_JobWork/frmChlnprn.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 9)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_e127c0()
    Dim rs_1c As ADODB.Recordset
    mField_64 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_320.Value & "' " & "order by bt,vchno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_320.Value & "' " & "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub PrintReport_e12f30(ByRef pArg1 As Variant)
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

Private Sub QueryData_e13630()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    mField_64 = "select * from control " & "where series = 'BILL' "
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from control " & "where series = 'BILL' ", gCon, adOpenDynamic, adLockOptimistic
    mField_94 = "Bill.rpt"
    If Not (rs_1c.RecordCount) Then
        mField_94 = Trim(rs_1c!prog_name) & ".rpt"
    End If
    mField_64 = "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,vchno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from inf " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub DeleteRecord_e14130()
    Dim rs_24 As ADODB.Recordset
    mField_98 = 12
    gCon.BeginTrans
    mField_64 = "delete from TEMPCHALLAN1"
    gCon.Execute "delete from TEMPCHALLAN1"
    mField_64 = "delete from TEMPCHALLAN2"
    gCon.Execute "delete from TEMPCHALLAN2"
    mField_64 = "select * from TEMPCHALLAN1 order by bt,tran_type,vchno"
    Set rs_24 = New ADODB.Recordset
    If rs_24.State = 1 Then
        rs_24.Close
    End If
    rs_24.Open "select * from TEMPCHALLAN1 order by bt,tran_type,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_64 = "select * from TEMPCHALLAN2 " & "order by bt,id_no"
    Set rs_24 = New ADODB.Recordset
    If rs_24.State = 1 Then
        rs_24.Close
    End If
    rs_24.Open "select * from TEMPCHALLAN2 " & "order by bt,id_no", gCon, adOpenDynamic, adLockOptimistic
    mField_64 = "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_320.Value & "' " & "  and vchno between '" & ctl_318.Value & "' and '" & ctl_31c.Value & "' " & _
        "order by bt,vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from pth " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "  and tran_type = '" & _
        ctl_320.Value & "' " & "  and vchno between '" & ctl_318.Value & "' and '" & ctl_31c.Value & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_64 = "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.tran_type = '" & ctl_320.Value & "' " & "  and vchno between '" & ctl_318.Value & "' and '" & _
        ctl_31c.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "  and a.tran_type = '" & ctl_320.Value & "' " & "  and vchno between '" & ctl_318.Value & "' and '" & _
        ctl_31c.Value & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name ", gCon, adOpenDynamic, adLockOptimistic
    Do
        rs_24.AddNew
        rs_24!bt = rs_24!bt
        rs_24!VchNo = rs_24!VchNo
        rs_24!tran_type = rs_24!tran_type
        rs_24!id_no = rs_24!id_no
        rs_24!acc_code = rs_24!acc_code
        rs_24!ItemName = rs_24!Name
        rs_24!broker = rs_24!agentcode
        mField_64 = "Select * from takadet " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
            "  and tran_type = '" & ctl_320.Value & "' " & "  and vchno='" & rs_24!VchNo & " " & _
            "order by bt,vchno"
        Set rs_24 = New ADODB.Recordset
        Do
            If Not rs_24.EOF Then
                If 1 <> 13 Then
                    If 1 = 25 Then
                        mField_64 = "select * from tempchallan2"
                    Else
                    End If
                End If
            End If
        Loop
    Loop
    rs_24!totPcs = rs_24
    rs_24.Update
    gCon.CommitTrans
End Sub

Private Sub PrintReport_e172c0()
    Dim rs_1c As ADODB.Recordset
    mField_64 = "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & "order by bt,name"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from trantype " & "where bt = '" & IIf(0, "PU", "SL") & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_320.ReportFileName = "tran_type"
End Sub
