VERSION 5.00
Begin VB.Form frmDnCnPrn
   Caption         =   "frmDnCnPrn"
   Begin MSComctlLib.ProgressBar prg_300
   End
End
Attribute VB_Name = "frmDnCnPrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmDnCnPrn (Forms/Transactions_Sales_Purchase_Orders/frmDnCnPrn.frm)
' SQL/ADO Procs : 8 (Total Procedures in Binary: 16)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9a As Variant
Private mField_9c As Variant
Private mField_9e As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a6 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_83a0e0()
    Dim rs_1c As ADODB.Recordset
    mField_70 = "Select * from inf " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
        ctl_318.Value & "' " & "order by bt,vchno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from inf " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
        ctl_318.Value & "' " & "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub QueryData_83ab20(ByRef pArg1 As Variant)
    Dim rs_40 As ADODB.Recordset
    Dim sVar_2c As String
    Dim sVar_30 As String
    Dim vVar_2c As Variant
    If pArg1 = 3 Then
    Else
        gCon.Execute "delete * from TmpSelectionVchNo"
        mField_b4 = "DN"
        Set rs_40 = New ADODB.Recordset
        mField_70 = "Select Tran_type from TranType WHERE BT = '" & "DN" & "' and Name = '" & ctl_318.Value & "'"
        rs_40.Open "Select Tran_type from TranType WHERE BT = '" & "DN" & "' and Name = '" & ctl_318.Value & _
            "'", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_40.RecordCount) Then
            gCon.Execute "Insert into TmpSelectionVchNo (BT, VchNo, Tran_Type) values( '" & "DN" & "', '" & _
                ctl_310.Value & "','" & rs_40!tran_type & "')"
        Else
        End If
        mField_70 = "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
            "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & _
            "' and '" & ctl_314.Value & "' " & "order by bt,vchno"
        Set rs_40 = New ADODB.Recordset
        rs_40.Open "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
            ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & _
            "' " & "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
        sVar_2c = 0x506610
        Call GetPrintSetup()
        mField_74 = vVar_2c
        Do
            If Not rs_40.EOF Then
                If mField_a6 <= 101 Then
                    Call Proc_009b65c0()
                    sVar_30 = 0
                Else
                    sVar_30 = 0
                End If
                sVar_30 = 0
                Call Proc_009d87d0()
                rs_40.MoveNext
            End If
        Loop
    End If
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_83c400()
    Dim rs_1c As ADODB.Recordset
    Call Proc_00703b80()
    mField_70 = "select * from control " & "where series = 'BILL' "
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "select * from control " & "where series = 'BILL' ", gCon, adOpenDynamic, adLockOptimistic
    mField_a0 = "Bill.rpt"
    If rs_1c.RecordCount > 0 Then
        mField_a0 = Trim(rs_1c!prog_name) & ".rpt"
        mField_a6 = rs_1c!no_1
    End If
    mField_70 = "Select * from inf " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "order by bt,vchno"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from inf " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub QueryData_83cdf0()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_14 As String
    Dim vVar_14 As Variant
    Dim vVar_240 As Variant
    mField_70 = "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
        ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & _
        "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
        ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "Select a.*,b.name " & "from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & _
        ctl_314.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select a.*,b.name " & "from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & _
        ctl_314.Value & "' " & "  and a.itemcode = b.itemcode " & _
        "order by bt,vchno,b.name ", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & _
        ctl_314.Value & "' " & "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & _
        ctl_314.Value & "' " & "  and a.addons = b.addons " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    sVar_14 = 0x5067c0
    Call GetPrintSetup()
    mField_74 = 0x5067c0
    Do
        mField_70 = "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' "
        Call OpenRecordset(mField_60, "select * " & "from accmst " & "where acc_code = '" & rs_20!acc_code & "' ")
        mField_70 = "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' "
        Call OpenRecordset(mField_64, "select * " & "from addr " & "where acc_code = '" & rs_20!acc_code & "' ")
        If Not (mField_64.RecordCount) Then
            mField_9e = 65535
        Else
        End If
        mField_9c = 1
        Do
            If mField_64.RecordCount <= 10 Then
                mField_9c = ""
            End If
        Loop
        mField_70 = "Select * from infrem " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
            "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno = '" & rs_20!VchNo & "' " & _
            "order by bt,vchno"
        Set rs_20 = New ADODB.Recordset
        rs_20.Open "Select * from infrem " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
            "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno = '" & rs_20!VchNo & "' " & _
            "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
        Do
            Do
                If Not rs_20.EOF Then
                    mField_8c = "CN"
                End If
            Loop
        Loop
        rs_20.Find "vchno = '" & "CN" & "'"
        Do
            If rs_20!VchNo = rs_20!VchNo Then
                mField_78 = rs_20!Name
                Call Proc_00705520()
                mField_78 = vVar_14
                sVar_14 = "#####0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_78 = vVar_240
                sVar_14 = "######0.000"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_78 = vVar_240
                sVar_14 = "########0.00"
                Call Proc_00705fd0()
                Call Proc_00705520()
                mField_78 = vVar_240
                rs_20.MoveNext
            End If
        Loop
        If 0 > rs_20!goodamt Then
            mField_78 = ""
            Call Proc_00705520()
            mField_78 = rs_20!VchNo
            mField_78 = ""
            sVar_14 = "########0.00"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mField_78 = vVar_240
        End If
        If Not (mField_64.RecordCount) Then
            rs_20.Find "vchno = '" & rs_20!VchNo & "'"
            Do
                If Not rs_20.EOF Then
                    mField_78 = ""
                    Call Proc_00705520()
                    mField_78 = vVar_14
                    sVar_14 = "##0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_78 = rs_20!Type & " " & rs_20!uom & 0x506834
                    sVar_14 = "########0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_78 = vVar_240
                End If
            Loop
        End If
        mField_78 = ""
        Call Proc_00705520()
        mField_78 = vVar_240
        mField_78 = ""
        sVar_14 = "########0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_78 = vVar_240
        rs_20.MoveNext
    Loop
End Sub

Private Sub Proc_008406e0()
    Dim vVar_11c As Variant
    Dim vVar_14 As Variant
    mField_78 = mField_60!Name
    Call Proc_00705520()
    mField_78 = vVar_11c
    mField_78 = IIf(mField_9e, mField_64!address_1, "")
    Call Proc_00705520()
    mField_78 = vVar_11c
    mField_78 = IIf(mField_9e, mField_64!address_2, "")
    Call Proc_00705520()
    mField_78 = vVar_14
    mField_78 = IIf(mField_9e, mField_64!address_3, "")
    Call Proc_00705520()
    mField_78 = vVar_11c
    mField_78 = IIf(mField_9e, mField_64!City, "")
    Call Proc_00705520()
    mField_78 = "ReMark-1  " & mField_4
    mField_78 = IIf(mField_9e, mField_64!State, "") & " " & IIf(mField_9e, mField_64!Pin, "")
    Call Proc_00705520()
    mField_78 = "ReMark-2  " & mField_8
End Sub

Public Sub Process_Pro(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant)
    Dim rs_20 As ADODB.Recordset
    mField_70 = "delete from billprn"
    mField_70 = "delete from billprnH"
    mField_70 = "select * from billprn " & "order by bt,tran_type,vchno"
    Call OpenRecordset(mField_48, "select * from billprn " & "order by bt,tran_type,vchno")
    mField_70 = "select * from billprnH " & "order by bt,tran_type,vchno"
    Call OpenRecordset(mField_4c, "select * from billprnH " & "order by bt,tran_type,vchno")
    mField_70 = "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
        pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    mField_70 = "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
        "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
    Set rs_20 = New ADODB.Recordset
    mField_70 = "Select a.*,b.name from pthl a, addons b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
        "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    mField_70 = "Select a.*,b.name from pthl1 a, addons1 b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' and '" & pArg3 & "' " & _
        "  and a.addons = b.addons " & "order by bt,vchno"
    Set rs_20 = New ADODB.Recordset
    If gDefaultTranType < "Debit Note" Then
        Do
            mField_70 = "select * from infrem " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
                "  and tran_type = '" & pArg1 & "' " & "  and vchno = '" & _
                "Select a.*,b.name from pthl1 a, addons1 b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
                "  and a.tran_type = '" & pArg1 & "' " & "  and vchno between '" & pArg2 & "' " & _
                "order by remCode"
            Set rs_20 = New ADODB.Recordset
        Loop
    End If
End Sub

Private Sub PrintReport_848d40()
    Dim rs_1c As ADODB.Recordset
    mField_70 = "Select * from trantype " & "where bt = '" & IIf(0, "DN", "CN") & "' " & "order by bt,name"
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from trantype " & "where bt = '" & IIf(0, "DN", "CN") & "' " & _
        "order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_318.ReportFileName = "tran_type"
End Sub

Private Sub DeleteRecord_8491a0()
    Dim rs_24 As ADODB.Recordset
    gCon.BeginTrans
    mField_70 = "delete from TEMPCHALLAN1"
    gCon.Execute "delete from TEMPCHALLAN1"
    mField_70 = "delete from TEMPCHALLAN2"
    gCon.Execute "delete from TEMPCHALLAN2"
    mField_70 = "select * from TEMPCHALLAN1 order by bt,tran_type,vchno"
    Set rs_24 = New ADODB.Recordset
    If rs_24.State = 1 Then
        rs_24.Close
    End If
    rs_24.Open "select * from TEMPCHALLAN1 order by bt,tran_type,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "select * from TEMPCHALLAN2 " & "order by bt,id_no"
    Set rs_24 = New ADODB.Recordset
    If rs_24.State = 1 Then
        rs_24.Close
    End If
    rs_24.Open "select * from TEMPCHALLAN2 " & "order by bt,id_no", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
        ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & _
        "order by bt,vchno"
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select * from pth " & "where bt = '" & IIf(0, "CN", "DN") & "' " & "  and tran_type = '" & _
        ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & _
        "order by bt,vchno", gCon, adOpenDynamic, adLockOptimistic
    mField_70 = "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & _
        ctl_314.Value & "' " & "  and a.itemcode = b.itemcode " & "order by bt,vchno,b.name "
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "Select a.*,b.name from ptl a, item b " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
        "  and a.tran_type = '" & ctl_318.Value & "' " & "  and vchno between '" & ctl_310.Value & "' and '" & _
        ctl_314.Value & "' " & "  and a.itemcode = b.itemcode " & _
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
        mField_70 = "Select * from takadet " & "where bt = '" & IIf(0, "CN", "DN") & "' " & _
            "  and tran_type = '" & ctl_318.Value & "' " & "  and vchno='" & rs_24!VchNo & " " & _
            "order by bt,vchno"
        Set rs_24 = New ADODB.Recordset
        Do
            If Not rs_24.EOF Then
                If 1 <> 13 Then
                    If 1 = 25 Then
                        mField_70 = "select * from tempchallan2"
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
