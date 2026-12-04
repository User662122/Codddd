VERSION 5.00
Begin VB.Form FrmDignosis
   Caption         =   "FrmDignosis"
   Begin VB.TextBox txt_Name
   End
   Begin VB.TextBox txt_agentcode
   End
End
Attribute VB_Name = "FrmDignosis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmDignosis (Forms/System_Admin_And_Company/FrmDignosis.frm)
' SQL/ADO Procs : 18 (Total Procedures in Binary: 20)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_170 As Variant
Private mField_1c8 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_88 As Variant
Private mField_8a As Variant
Private mField_8c As Variant
Private mField_8e As Variant
Private mField_90 As Variant
Private mField_92 As Variant
Private mField_94 As Variant
Private mField_96 As Variant
Private mField_98 As Variant
Private mField_9a As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c0 As Variant
Private mField_dc As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_109a1f0()
    Dim vVar_3c As Variant
    mField_98 = 0
    mField_9a = 0
    mField_9c = 0
    Do
        If 0 <> "Account" Then
            mField_8c = 65535
        End If
        If 0 <> "Item" Then
            mField_90 = 65535
        End If
        If 0 <> "AddOns" Then
            mField_92 = 65535
        End If
        If 0 <> "Address" Then
            mField_8e = 65535
        End If
        If 0 <> "Main File" Then
            mField_94 = 65535
        End If
    Loop
    mField_8a = 65535
    gCon.Execute "update PayHist set Check_Sys = ' '"
    gCon.Execute "update EFF set Check_Sys = ' ' "
    gCon.Execute "update BILLHIST set Check_Sys = ' ' "
    txt_agentcode.Text = "File - INF"
    txt_Name.Text = "Activity - BT+TRAN_TYPE with TRAN TYPE MASTER"
    mField_74 = "select * from Inf where (bt+Tran_Type) not in (select BT+Tran_type from TranType)"
    Set mField_44 = New ADODB.Recordset
    mField_44.Open "select * from Inf where (bt+Tran_Type) not in (select BT+Tran_type from TranType)", gCon, adOpenDynamic, adLockOptimistic
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If Not mField_44.EOF Then
        If mField_44 = 0 Then
            Set mField_44 = New ADODB.Recordset
        End If
        mField_44.MoveFirst
        Do
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If Not mField_44.EOF Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                Set mField_44 = New ADODB.Recordset
                mField_44.MoveNext
            End If
        Loop
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Close
    vVar_3c.Text = "Activity - Duplicate ID_NO"
    mField_74 = "select a.BT,a.Id_no,count(*) AS NOS " & "from inf a " & "group by A.BT,a.Id_No " & _
        "having count(*) > 1"
    Set mField_44 = New ADODB.Recordset
    mField_44.Open "select a.BT,a.Id_no,count(*) AS NOS " & "from inf a " & "group by A.BT,a.Id_No " & _
        "having count(*) > 1", gCon, adOpenDynamic, adLockOptimistic
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If Not (mField_44.RecordCount) Then
        If mField_44 = 0 Then
            Set mField_44 = New ADODB.Recordset
        End If
        mField_44.MoveFirst
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If Not mField_44.EOF Then
        If mField_44 = 0 Then
            Set mField_44 = New ADODB.Recordset
        End If
        mField_44.MoveFirst
        Do
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If Not mField_44.EOF Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                Set mField_44 = New ADODB.Recordset
                mField_44.MoveNext
            End If
        Loop
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Close
    vVar_3c.Text = "Activity - Duplicate Voucher No"
    mField_74 = "select a.BT,a.Tran_type,a.VchNo,count(*) AS NOS " & "from inf a " & _
        "group by a.BT,a.Tran_type,a.VchNo " & "having count(*) > 1 "
    Set mField_44 = New ADODB.Recordset
    mField_44.Open "select a.BT,a.Tran_type,a.VchNo,count(*) AS NOS " & "from inf a " & _
        "group by a.BT,a.Tran_type,a.VchNo " & "having count(*) > 1 ", gCon, adOpenDynamic, adLockOptimistic
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If Not mField_44.EOF Then
        If mField_44 = 0 Then
            Set mField_44 = New ADODB.Recordset
        End If
        mField_44.MoveFirst
        Do
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If Not mField_44.EOF Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                Set mField_44 = New ADODB.Recordset
                mField_44.MoveNext
            End If
        Loop
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Close
    vVar_3c.Text = "Activity - Max. No. in perticular BT"
    mField_74 = "select * from Control"
    Set mRsTemp = New ADODB.Recordset
    mRsTemp.Open "select * from Control", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select a.BT,max(id_No) AS NOS " & "from inf a " & "group by a.BT "
    Set mField_44 = New ADODB.Recordset
    mField_44.Open "select a.BT,max(id_No) AS NOS " & "from inf a " & _
        "group by a.BT ", gCon, adOpenDynamic, adLockOptimistic
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If Not (mField_44.RecordCount) Then
        If mField_44 = 0 Then
            Set mField_44 = New ADODB.Recordset
        End If
        mField_44.MoveFirst
        Do
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If Not mField_44.EOF Then
                Set mRsTemp = New ADODB.Recordset
                Set mField_44 = New ADODB.Recordset
                mRsTemp.Find "Prog_name = '" & mField_44!bt & "'"
                Set mRsTemp = New ADODB.Recordset
                If Not mRsTemp.EOF Then
                    If mRsTemp = 0 Then
                        Set mRsTemp = New ADODB.Recordset
                    End If
                    If mField_44 = 0 Then
                        Set mField_44 = New ADODB.Recordset
                    End If
                    If Val(mField_44.Fields(0x54b388)) <> mRsTemp!no_1 Then
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                    End If
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                mField_44.MoveNext
            End If
        Loop
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Close
    vVar_3c.Text = "Activity - TAX CODE"
    mField_74 = "select * from Inf where not isnull(TaxCode) and (TaxCode) not in (select TaxCode from TaxCode)"
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Open "select * from Inf where not isnull(TaxCode) and (TaxCode) not in (select TaxCode from TaxCode)", gCon, adOpenDynamic, adLockOptimistic
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If Not mField_44.EOF Then
        If mField_44 = 0 Then
            Set mField_44 = New ADODB.Recordset
        End If
        mField_44.MoveFirst
        Do
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If Not mField_44.EOF Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                Set mField_44 = New ADODB.Recordset
                mField_44.MoveNext
            End If
        Loop
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Close
    vVar_3c.Text = "Activity - AGENT CODE"
    mField_74 = "select * from Inf where AgentCode <> 0 and (AgentCode) not in (select AgentCode from AgentMst)"
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Open "select * from Inf where AgentCode <> 0 and (AgentCode) not in (select AgentCode from AgentMst)", gCon, adOpenDynamic, adLockOptimistic
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If Not mField_44.EOF Then
        If mField_44 = 0 Then
            Set mField_44 = New ADODB.Recordset
        End If
        mField_44.MoveFirst
        Do
            Do
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If Not mField_44.EOF Then
                    If mField_44 = 0 Then
                        Set mField_44 = New ADODB.Recordset
                    End If
                    Set mField_44 = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Close
    mField_74 = "select ACC_CODE from AccMst"
    Set mRsAux = New ADODB.Recordset
    mRsAux.Open "select ACC_CODE from AccMst", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select * from Eff"
    Set mField_48 = New ADODB.Recordset
    mField_48.Open "select * from Eff", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, " & "ACC_CODE, TRAN_TYPE, TAXCODE from PTH"
    Set mField_4c = New ADODB.Recordset
    mField_4c.Open "select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, " & _
        "ACC_CODE, TRAN_TYPE, TAXCODE from PTH", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, ID_NO, VCHNO, TRAN_TYPE from PTL"
    Set mSql = New ADODB.Recordset
    mSql.Open "select BT, ID_NO, VCHNO, TRAN_TYPE from PTL", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select  BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, " & "TRAN_TYPE,CHECK_SYS from BillHist"
    Set mField_54 = New ADODB.Recordset
    mField_54.Open "select  BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, " & _
        "TRAN_TYPE,CHECK_SYS from BillHist", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT,ID_NO,ACC_CODE,VCHNO,VCHDATE, " & "REFNO, REFDATE, TRAN_TYPE, TRAN_AMT, " & _
        "DBCR, ENTRY_DATE,USERID, TAXCODE from Inf"
    Set mField_44 = New ADODB.Recordset
    mField_44.Open "select BT,ID_NO,ACC_CODE,VCHNO,VCHDATE, " & "REFNO, REFDATE, TRAN_TYPE, TRAN_AMT, " & _
        "DBCR, ENTRY_DATE,USERID, TAXCODE from Inf", gCon, adOpenDynamic, adLockOptimistic
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    Set mRsAux = New ADODB.Recordset
    mRsAux.Close
    Set mField_48 = New ADODB.Recordset
    mField_48.Close
    Set mField_4c = New ADODB.Recordset
    mField_4c.Close
    Set mSql = New ADODB.Recordset
    mSql.Close
    Set mField_54 = New ADODB.Recordset
    mField_54.Close
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    mField_44.Close
    txt_agentcode.Text = "File - EFF"
    txt_Name.Text = "Activity - Checking BT + TRAN_TYPE with TRAN_TYPE master"
    mField_74 = "select BT, TRAN_TYPE from Eff where (bt+Tran_Type) not in (select BT+Tran_type from TranType)"
    Set mField_48 = New ADODB.Recordset
    mField_48.Open "select BT, TRAN_TYPE from Eff where (bt+Tran_Type) not in (select BT+Tran_type from TranType)", gCon, adOpenDynamic, adLockOptimistic
    If mField_48 = 0 Then
        Set mField_48 = New ADODB.Recordset
    End If
    If mField_48 = 0 Then
        Set mField_48 = New ADODB.Recordset
    End If
    If Not mField_48.EOF Then
        Do
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If Not mField_48.EOF Then
                If mField_48 = 0 Then
                    Set mField_48 = New ADODB.Recordset
                End If
                If mField_48 = 0 Then
                    Set mField_48 = New ADODB.Recordset
                End If
                Set mField_48 = New ADODB.Recordset
                mField_48.MoveNext
            End If
        Loop
    End If
    If mField_48 = 0 Then
        Set mField_48 = New ADODB.Recordset
    End If
    mField_48.Close
    mField_74 = "select BT, ID_NO, VCHNO, VCHDATE, TRAN_AMT from Inf"
    Set mField_44 = New ADODB.Recordset
    mField_44.Open "select BT, ID_NO, VCHNO, VCHDATE, TRAN_AMT from Inf", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select Acc_Code,name,Acc_type from AccMst"
    Set mRsAux = New ADODB.Recordset
    mRsAux.Open "select Acc_Code,name,Acc_type from AccMst", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, ID_NO, ACC_CODE, TRAN_AMT, CHECK_SYS from BillHist"
    Set mField_54 = New ADODB.Recordset
    mField_54.Open "select BT, ID_NO, ACC_CODE, TRAN_AMT, CHECK_SYS from BillHist", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, ID_NO, VCHNO, VCHDATE, ACC_CODE, TRAN_AMT, DBCR, " & _
        "ACC_CODE2, TRAN_TYPE, CHECK_SYS from Eff"
    Set mField_48 = New ADODB.Recordset
    mField_48.Open "select BT, ID_NO, VCHNO, VCHDATE, ACC_CODE, TRAN_AMT, DBCR, " & _
        "ACC_CODE2, TRAN_TYPE, CHECK_SYS from Eff", gCon, adOpenDynamic, adLockOptimistic
    Set mField_48 = New ADODB.Recordset
    If mField_48 = 0 Then
        Set mField_48 = New ADODB.Recordset
    End If
    Set mField_44 = New ADODB.Recordset
    mField_44.Close
    Set mRsAux = New ADODB.Recordset
    mRsAux.Close
    If mField_48 = 0 Then
        Set mField_48 = New ADODB.Recordset
    End If
    mField_48.Close
    Set mField_54 = New ADODB.Recordset
    mField_54.Close
    txt_agentcode.Text = "File - BILLHIST"
    mField_74 = "select a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.ADJ_AMT, A.REFNO, A.REFDATE, " & _
        "A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, " & "A.CHECK_SYS,count(*) AS NOS " & _
        "from billhist a " & "group by a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.ADJ_AMT, A.REFNO, A.REFDATE, " & "A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, " & _
        "A.CHECK_SYS " & "having count(*) > 1"
    Set mField_6c = New ADODB.Recordset
    mField_6c.Open "select a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.ADJ_AMT, A.REFNO, A.REFDATE, " & "A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, " & _
        "A.CHECK_SYS,count(*) AS NOS " & "from billhist a " & _
        "group by a.BT, a.Id_no, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.ADJ_AMT, A.REFNO, A.REFDATE, " & _
        "A.TRAN_TYPE, a.tran_amt, OP_flag, Print_flag, " & "A.CHECK_SYS " & _
        "having count(*) > 1", gCon, adOpenDynamic, adLockOptimistic
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If Not mField_6c.EOF Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
        mField_6c.MoveFirst
        Do
            Do
                If mField_6c = 0 Then
                    Set mField_6c = New ADODB.Recordset
                End If
                If Not mField_6c.EOF Then
                    If mField_6c = 0 Then
                        Set mField_6c = New ADODB.Recordset
                    End If
                    If mField_6c = 0 Then
                        Set mField_6c = New ADODB.Recordset
                    End If
                    If mField_6c = 0 Then
                        Set mField_6c = New ADODB.Recordset
                    End If
                    If mField_6c = 0 Then
                        Set mField_6c = New ADODB.Recordset
                    End If
                    Set mField_6c = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    mField_6c.Close
    mField_74 = "select BT, ID_NO, ACC_CODE, VCHNO, VCHDATE, REFNO, REFDATE, " & "TRAN_AMT from Inf"
    Set mField_44 = New ADODB.Recordset
    mField_44.Open "select BT, ID_NO, ACC_CODE, VCHNO, VCHDATE, REFNO, REFDATE, " & _
        "TRAN_AMT from Inf", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, ID_NO, ACC_CODE, TRAN_AMT from Eff"
    Set mField_48 = New ADODB.Recordset
    mField_48.Open "select BT, ID_NO, ACC_CODE, TRAN_AMT from Eff", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select a.BT,a.Id_no,count(*) AS NOS " & "from billhist a where len(trim(check_Sys)) = 0 " & _
        "group by A.BT,a.Id_No " & "having count(*) > 1 "
    Set mField_54 = New ADODB.Recordset
    mField_54.Open "select a.BT,a.Id_no,count(*) AS NOS " & _
        "from billhist a where len(trim(check_Sys)) = 0 " & "group by A.BT,a.Id_No " & _
        "having count(*) > 1 ", gCon, adOpenDynamic, adLockOptimistic
    If mField_54 = 0 Then
        Set mField_54 = New ADODB.Recordset
    End If
    If mField_54 = 0 Then
        Set mField_54 = New ADODB.Recordset
    End If
    If Not mField_54.EOF Then
        Set mField_54 = New ADODB.Recordset
        mField_54.MoveFirst
        Do
            Do
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                If Not mField_54.EOF Then
                    If mField_54 = 0 Then
                        Set mField_54 = New ADODB.Recordset
                    End If
                    If mField_54 = 0 Then
                        Set mField_54 = New ADODB.Recordset
                    End If
                    Set mField_54 = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mField_54 = 0 Then
        Set mField_54 = New ADODB.Recordset
    End If
    mField_54.Close
    mField_74 = "select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, ACC_CODE, " & _
        "TRAN_AMT, TRAN_TYPE, CHECK_SYS from BillHist"
    If mField_54 = 0 Then
        Set mField_54 = New ADODB.Recordset
    End If
    mField_54.Open "select BT, ID_NO, VCHNO, VCHDATE, REFNO, REFDATE, ACC_CODE, " & _
        "TRAN_AMT, TRAN_TYPE, CHECK_SYS from BillHist", gCon, adOpenDynamic, adLockOptimistic
    If mField_8a <> 0 Then
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
    End If
    Set mField_44 = New ADODB.Recordset
    mField_44.Close
    Set mField_48 = New ADODB.Recordset
    mField_48.Close
    If mField_54 = 0 Then
        Set mField_54 = New ADODB.Recordset
    End If
    mField_54.Close
    txt_agentcode.Text = "File - PAYHIST"
    txt_Name.Text = "Activity - Checking BT + TRAN_TYPE with TRAN_TYPE master"
    mField_74 = "select a.BT, a.Id_no, a.BT2, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.BILL_AMT, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, " & _
        "A.OUR_VCHNO, A.OUR_VCHDATE, A.OUR_TRAN_TYPE, A.TRAN_TYPE, " & _
        "A.DISC_AMT, A.NEW_VCHNO, A.NEW_our_VCHNO, A.CHECK_SYS,count(*) AS NOS " & "from payhist a " & _
        "group by a.BT, a.Id_no, a.BT2, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.BILL_AMT, A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, " & _
        "A.OUR_VCHNO, A.OUR_VCHDATE, A.OUR_TRAN_TYPE, A.TRAN_TYPE, " & _
        "A.DISC_AMT, A.NEW_VCHNO, A.NEW_our_VCHNO, A.CHECK_SYS " & "having count(*) > 1"
    Set mField_6c = New ADODB.Recordset
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If Not (mField_44.RecordCount) Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If Not mField_54.BOF Then
        Do
            If mField_6c = 0 Then
                Set mField_6c = New ADODB.Recordset
            End If
            If Not mField_54.BOF Then
                If mField_6c = 0 Then
                    Set mField_6c = New ADODB.Recordset
                End If
                If mField_6c = 0 Then
                    Set mField_6c = New ADODB.Recordset
                End If
                If mField_6c = 0 Then
                    Set mField_6c = New ADODB.Recordset
                End If
                If mField_6c = 0 Then
                    Set mField_6c = New ADODB.Recordset
                End If
                Set mField_6c = New ADODB.Recordset
            End If
        Loop
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If mField_98 <> 0 Then
        mField_74 = "select BT,OUR_TRAN_TYPE from PayHist where (bt+Our_Tran_Type) not in (select BT+Tran_type from TranType)"
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Not mField_54.BOF Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Do
                Do
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Not mField_54.BOF Then
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        Set Me = New ADODB.Recordset
                    End If
                Loop
            Loop
        End If
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "select BT2,TRAN_TYPE from PayHist where (bt2+Tran_Type) not in (select BT+Tran_type from TranType)"
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not mField_54.BOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Do
            Do
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Not mField_54.BOF Then
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    Set Me = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "SELECT a.BT2, a.Tran_Type, a.VchNo, Sum(a.Adj_Amt) as " & _
        " hpadj FROM payhist AS a GROUP BY a.BT2, a.Tran_Type, a.VchNo "
    Set Me = New ADODB.Recordset
    Me.Open "SELECT a.BT2, a.Tran_Type, a.VchNo, Sum(a.Adj_Amt) as " & _
        " hpadj FROM payhist AS a GROUP BY a.BT2, a.Tran_Type, a.VchNo ", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "SELECT BT, TRAN_TYPE, VCHNO, REFNO, REFDATE from INF"
    Set Me = New ADODB.Recordset
    mField_70.Open "SELECT BT, TRAN_TYPE, VCHNO, REFNO, REFDATE from INF", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, ID_NO, TRAN_TYPE, VCHNO, VCHDATE, ACC_CODE, " & "TRAN_AMT from INF"
    Set Me = New ADODB.Recordset
    mField_44.Open "select BT, ID_NO, TRAN_TYPE, VCHNO, VCHDATE, ACC_CODE, " & _
        "TRAN_AMT from INF", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, TRAN_TYPE, VCHNO, VCHDATE, TRAN_AMT, " & "ACC_CODE, ADJ_AMT from BillHist"
    Set Me = New ADODB.Recordset
    mField_54.Open "select BT, TRAN_TYPE, VCHNO, VCHDATE, TRAN_AMT, " & _
        "ACC_CODE, ADJ_AMT from BillHist", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select * from OpPayHist"
    Set Me = New ADODB.Recordset
    mField_5c.Open "select * from OpPayHist", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select BT, ID_NO, ACC_CODE from EFF"
    Set Me = New ADODB.Recordset
    mField_48.Open "select BT, ID_NO, ACC_CODE from EFF", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "select * from PayHist"
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Open "select * from PayHist", gCon, adOpenDynamic, adLockOptimistic
    Set mField_54 = New ADODB.Recordset
    If mField_54 = 0 Then
        Set mField_54 = New ADODB.Recordset
    End If
    Set mField_58 = New ADODB.Recordset
    mField_58.Close
    Set mField_54 = New ADODB.Recordset
    mField_54.Close
    Set mField_5c = New ADODB.Recordset
    mField_5c.Close
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    Set mField_70 = New ADODB.Recordset
    mField_70.Close
    Set mField_48 = New ADODB.Recordset
    mField_48.Close
    Set mField_44 = New ADODB.Recordset
    mField_44.Close
    txt_agentcode.Text = "File - OPBILL"
    txt_Name.Text = ""
    Me = "select a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, " & _
        "A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, " & _
        "A.Id_No, A.Check_Sys, count(*) AS NOS " & "from OpBill a " & _
        "group by a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, " & _
        "A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, " & "A.Id_No, A.Check_Sys " & _
        "having count(*) > 1"
    If Not ("select a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, " & "A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, " & "A.Id_No, A.Check_Sys, count(*) AS NOS " & "from OpBill a " & "group by a.BT, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.REFNO, A.REFDATE, A.bankname, A.ChqNo, A.ChqDate, " & "A.Amount, A.BankDate, A.Acc_Code2, A.Naration, A.Tran_Type, " & "A.Id_No, A.Check_Sys " & "having count(*) > 1") Then
        Set Me = New ADODB.Recordset
    End If
    Me.Open Me, gCon, adOpenDynamic, adLockOptimistic
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                Me.MoveNext
            End If
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    Me = "select a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, " & _
        "A.Tran_Type, A.Check_Sys, count(*) AS NOS " & "from OpPayHist a " & _
        "group by a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & _
        "A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, " & "A.Tran_Type, A.Check_Sys " & _
        "having count(*) > 1"
    If Not ("select a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, " & "A.Tran_Type, A.Check_Sys, count(*) AS NOS " & "from OpPayHist a " & "group by a.BT, A.ID_NO, A.VCHNO, A.VCHDATE, A.ACC_CODE, " & "A.TOTAL_AMT, A.ADJ_AMT, A.REFNO, A.REFDATE, A.NARATION, " & "A.Tran_Type, A.Check_Sys " & "having count(*) > 1") Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                Me.MoveNext
            End If
        Loop
    End If
End Sub

Private Sub QueryData_10a2a30()
    txt_agentcode.Text = "File - ACCBOM"
    txt_Name.Text = "Activity - Checking PARENT CODE"
    mField_74 = "Select * from AccBom Where len(trim(parent_code)) = 0"
    Set mRsCheck = New ADODB.Recordset
    mRsCheck.Open "Select * from AccBom Where len(trim(parent_code)) = 0", gCon, adOpenDynamic, adLockOptimistic
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Close
    txt_Name.Text = "Activity - Checking PARENT CODE in ACCMST"
    mField_74 = "select * from AccBom where (Parent_code) not in (select Acc_Code from AccMst)"
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Open "select * from AccBom where (Parent_code) not in (select Acc_Code from AccMst)", gCon, adOpenDynamic, adLockOptimistic
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck.RecordCount = 4 Then
        If mRsCheck = 0 Then
            Set mRsCheck = New ADODB.Recordset
        End If
        mRsCheck.MoveFirst
        Do
            Do
                If mRsCheck = 0 Then
                    Set mRsCheck = New ADODB.Recordset
                End If
                If Not mRsCheck.EOF Then
                    If mRsCheck = 0 Then
                        Set mRsCheck = New ADODB.Recordset
                    End If
                    Set mRsCheck = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Close
    txt_Name.Text = "Activity - Checking COMPON CODE"
    mField_74 = "Select * from AccBom Where len(trim(compon_code)) = 0"
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Open "Select * from AccBom Where len(trim(compon_code)) = 0", gCon, adOpenDynamic, adLockOptimistic
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Close
    txt_Name.Text = "Activity - Checking COMPON CODE in ACCMST"
    mField_74 = "select * from AccBom where (Compon_code) not in (select Acc_Code from AccMst)"
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Open "select * from AccBom where (Compon_code) not in (select Acc_Code from AccMst)", gCon, adOpenDynamic, adLockOptimistic
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If Not mRsCheck.EOF Then
        If mRsCheck = 0 Then
            Set mRsCheck = New ADODB.Recordset
        End If
        mRsCheck.MoveFirst
        Do
            Do
                If mRsCheck = 0 Then
                    Set mRsCheck = New ADODB.Recordset
                End If
                If Not mRsCheck.EOF Then
                    If mRsCheck = 0 Then
                        Set mRsCheck = New ADODB.Recordset
                    End If
                    Set mRsCheck = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Close
    txt_Name.Text = "Activity - Checking DUPLICATE COMPON CODE"
    mField_74 = "select a.Compon_Code,count(*) AS NOS " & "from ACCBOM a " & "group by a.Compon_Code " & _
        "having count(*) > 1"
    Set mRsCheck = New ADODB.Recordset
    mRsCheck.Open "select a.Compon_Code,count(*) AS NOS " & "from ACCBOM a " & "group by a.Compon_Code " & _
        "having count(*) > 1", gCon, adOpenDynamic, adLockOptimistic
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    If Not mRsCheck.EOF Then
        Do
            If mRsCheck = 0 Then
                Set mRsCheck = New ADODB.Recordset
            End If
            If Not mRsCheck.EOF Then
                If mRsCheck = 0 Then
                    Set mRsCheck = New ADODB.Recordset
                End If
                Set mRsCheck = New ADODB.Recordset
                mRsCheck.MoveNext
            End If
        Loop
    End If
    If mRsCheck = 0 Then
        Set mRsCheck = New ADODB.Recordset
    End If
    mRsCheck.Close
End Sub

Private Sub QueryData_10a3c70()
    mField_96 = 65535
    txt_agentcode.Text = "File - ACCMST"
    txt_Name.Text = "Activity - Checking ACC_CODE"
    mField_74 = "Select acc_code,name from AccMst Where len(trim(Acc_code)) = 0"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "Select acc_code,name from AccMst Where len(trim(Acc_code)) = 0", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - Checking DUPLICATE ACC_CODE"
    mField_74 = "select a.Acc_Code,count(*) AS NOS " & "from ACCMST a " & "group by a.Acc_Code " & _
        "having count(*) > 1"
    Set mRsAux = New ADODB.Recordset
    mRsAux.Open "select a.Acc_Code,count(*) AS NOS " & "from ACCMST a " & "group by a.Acc_Code " & _
        "having count(*) > 1", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        Do
            If mRsAux = 0 Then
                Set mRsAux = New ADODB.Recordset
            End If
            If Not mRsAux.EOF Then
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                Set mRsAux = New ADODB.Recordset
                mRsAux.MoveNext
            End If
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - ACC_CODE in ACCBOM"
    mField_74 = "select acc_Code,name from AccMst where (Acc_code) not in (select Compon_Code from AccBom)"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select acc_Code,name from AccMst where (Acc_code) not in (select Compon_Code from AccBom)", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - ACC_CODE with CONTROL"
    mField_74 = "Select max(Acc_Code) as maxcode from AccMst where acc_Code <> 'A100000001'"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "Select max(Acc_Code) as maxcode from AccMst where acc_Code <> 'A100000001'", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mField_74 = "Select * from Control where Prog_name ='ACCMST' and Series = 'A'"
    Set mRsTemp = New ADODB.Recordset
    mRsTemp.Open "Select * from Control where Prog_name ='ACCMST' and Series = 'A'", gCon, adOpenDynamic, adLockOptimistic
    Set mRsTemp = New ADODB.Recordset
    mRsTemp.Close
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - NULL NAME "
    mField_74 = "Select acc_code,name from AccMst Where len(trim(Name)) = 0"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "Select acc_code,name from AccMst Where len(trim(Name)) = 0", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - DUPLICATE NAME "
    mField_74 = "select a.Name,count(*) AS NOS " & "from ACCMST a " & "group by a.Name " & "having count(*) > 1"
    Set mRsAux = New ADODB.Recordset
    mRsAux.Open "select a.Name,count(*) AS NOS " & "from ACCMST a " & "group by a.Name " & _
        "having count(*) > 1", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - ACC_TYPE NULL"
    mField_74 = "Select acc_code,Name from AccMst Where len(trim(Acc_type)) = 0"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "Select acc_code,Name from AccMst Where len(trim(Acc_type)) = 0", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - checking ACC_TYPE NULL"
    mField_74 = "select name,acc_type from AccMst where (Acc_type) not in (select Acc_Type from Acc_type)"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select name,acc_type from AccMst where (Acc_type) not in (select Acc_Type from Acc_type)", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - Checking GRP_FLAG"
    mField_74 = "select name,Grp_Flag from AccMst where (Grp_Flag <> 'Y' and Grp_Flag <> 'N')"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select name,Grp_Flag from AccMst where (Grp_Flag <> 'Y' and Grp_Flag <> 'N')", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - Checking GRP_FLAG"
    Me = "select acc_Code,name,Grp_flag from AccMst where (Grp_flag = 'Y' and  (acc_code) not in (select Parent_code from AccBom))"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    Me = "select a.*,b.parent_code from accmst a, AccBom b where a.grp_flag =  'N' and a.acc_code = b.parent_code"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select a.*,b.parent_code from accmst a, AccBom b where a.grp_flag =  'N' and a.acc_code = b.parent_code", gCon, adOpenDynamic, adLockOptimistic
    Set mRsAux = New ADODB.Recordset
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    txt_Name.Text = "Activity - Checking OPENING BALANCE"
    mField_74 = "select name,op_Bal from AccMst where  op_bal < 0"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select name,op_Bal from AccMst where  op_bal < 0", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - Checking OPENING DEBIT AND CREDIT"
    mField_74 = "select sum(iif(Op_dbcr = 'D',op_Bal,0)) AS DBAMT," & _
        "sum(iif(Op_dbcr = 'C',op_bal,0)) AS CRAMT from AccMst where grp_Flag = 'N'"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select sum(iif(Op_dbcr = 'D',op_Bal,0)) AS DBAMT," & _
        "sum(iif(Op_dbcr = 'C',op_bal,0)) AS CRAMT from AccMst where grp_Flag = 'N'", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - Checking OP_DBCR"
    mField_74 = "select name,Op_dbcr from AccMst where (Op_dbcr <> 'D' and Op_dbcr <> 'C')"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select name,Op_dbcr from AccMst where (Op_dbcr <> 'D' and Op_dbcr <> 'C')", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
    txt_Name.Text = "Activity - checking SYS_FLAG"
    mField_74 = "select name,Sys_flag from AccMst where (Sys_flag <> 'Y' and Sys_flag <> 'N')"
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Open "select name,Sys_flag from AccMst where (Sys_flag <> 'Y' and Sys_flag <> 'N')", gCon, adOpenDynamic, adLockOptimistic
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    If Not mRsAux.EOF Then
        If mRsAux = 0 Then
            Set mRsAux = New ADODB.Recordset
        End If
        mRsAux.MoveFirst
        Do
            Do
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Not mRsAux.EOF Then
                    If mRsAux = 0 Then
                        Set mRsAux = New ADODB.Recordset
                    End If
                    Set mRsAux = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
End Sub

Private Sub QueryData_10a78c0()
    txt_agentcode.Text = "File - ADDONS"
    txt_Name.Text = "Activity - checking ACCMST"
    mField_74 = "Select * from AccMst"
    Set Me = New ADODB.Recordset
    Me.Open "Select * from AccMst", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "Select * from AddOns"
    Set mField_6c = New ADODB.Recordset
    mField_6c.Open "Select * from AddOns", gCon, adOpenDynamic, adLockOptimistic
    Set mField_6c = New ADODB.Recordset
    If Not (mField_6c.RecordCount) Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If Not (mField_6c.RecordCount) Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
        mField_6c.MoveFirst
    End If
    Do
        Set mField_6c = New ADODB.Recordset
        If Not mField_6c.EOF Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Me.MoveFirst
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set mField_6c = New ADODB.Recordset
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_6c.EOF Then
                Set mField_44 = New ADODB.Recordset
                If mField_6c = 0 Then
                    Set mField_6c = New ADODB.Recordset
                End If
            End If
            Set Me = New ADODB.Recordset
            Me.MoveFirst
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set mField_6c = New ADODB.Recordset
            Set mRsAux = New ADODB.Recordset
            If mField_6c.EOF Then
                Set mField_44 = New ADODB.Recordset
                Set mField_6c = New ADODB.Recordset
            End If
            Set mField_6c = New ADODB.Recordset
        End If
    Loop
    ctl_318.Value = 8
    mField_6c.Close
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
End Sub

Private Sub QueryData_10a87f0()
    txt_agentcode.Text = "File - ADDR"
    txt_Name.Text = "Activity - checking with ACCMST"
    mField_74 = "Select * from AccMst"
    Set mRsAux = New ADODB.Recordset
    mRsAux.Open "Select * from AccMst", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "Select * from Addr"
    Set mField_6c = New ADODB.Recordset
    mField_6c.Open "Select * from Addr", gCon, adOpenDynamic, adLockOptimistic
    Set mField_6c = New ADODB.Recordset
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If Not mField_6c.EOF Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
        mField_6c.MoveFirst
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
    Else
        Do
            If mField_6c = 0 Then
                Set mField_6c = New ADODB.Recordset
            End If
            If Not mField_6c.EOF Then
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                mRsAux.MoveFirst
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                Set mField_6c = New ADODB.Recordset
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If mField_6c.EOF Then
                    Set mField_6c = New ADODB.Recordset
                End If
                Set mField_6c = New ADODB.Recordset
                mField_6c.MoveNext
            End If
        Loop
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    mField_6c.Close
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
End Sub

Private Sub QueryData_10a91e0()
    txt_agentcode.Text = "File - ADDR_SHIP"
    txt_Name.Text = "Activity - checking with ACCMST"
    mField_74 = "Select * from AccMst"
    Set mRsAux = New ADODB.Recordset
    mRsAux.Open "Select * from AccMst", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "Select * from Addr_Ship"
    Set mField_6c = New ADODB.Recordset
    mField_6c.Open "Select * from Addr_Ship", gCon, adOpenDynamic, adLockOptimistic
    Set mField_6c = New ADODB.Recordset
    If Not (mField_6c.RecordCount) Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
    Else
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    If Not (mField_6c.RecordCount) Then
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
        mField_6c.MoveFirst
        Do
            If mField_6c = 0 Then
                Set mField_6c = New ADODB.Recordset
            End If
            If Not mField_6c.EOF Then
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                mRsAux.MoveFirst
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                Set mField_6c = New ADODB.Recordset
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If mField_6c.EOF Then
                    Set mField_6c = New ADODB.Recordset
                End If
                Set mField_6c = New ADODB.Recordset
                mField_6c.MoveNext
            End If
        Loop
    End If
    If mField_6c = 0 Then
        Set mField_6c = New ADODB.Recordset
    End If
    mField_6c.Close
    If mRsAux = 0 Then
        Set mRsAux = New ADODB.Recordset
    End If
    mRsAux.Close
End Sub

Private Sub QueryData_10a9be0()
    txt_agentcode.Text = "File - ITEM"
    mField_74 = "Select * from AccMst"
    Set mRsAux = New ADODB.Recordset
    mRsAux.Open "Select * from AccMst", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "Select * from Item"
    Set mField_64 = New ADODB.Recordset
    mField_64.Open "Select * from Item", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "Select * from CatMast"
    Set mField_6c = New ADODB.Recordset
    mField_6c.Open "Select * from CatMast", gCon, adOpenDynamic, adLockOptimistic
    mField_74 = "Select * from UnitMst"
    Set mField_70 = New ADODB.Recordset
    mField_70.Open "Select * from UnitMst", gCon, adOpenDynamic, adLockOptimistic
    If mField_64 = 0 Then
        Set mField_64 = New ADODB.Recordset
    End If
    If Not (mField_64.RecordCount) Then
        If mField_64 = 0 Then
            Set mField_64 = New ADODB.Recordset
        End If
    Else
    End If
    If mField_64 = 0 Then
        Set mField_64 = New ADODB.Recordset
    End If
    If Not (mField_64.RecordCount) Then
        If mField_64 = 0 Then
            Set mField_64 = New ADODB.Recordset
        End If
        mField_64.MoveFirst
        Do
            Do
                If mField_64 = 0 Then
                    Set mField_64 = New ADODB.Recordset
                End If
                txt_Name.Text = "Activity - checking with ACCMST"
                If mField_64 = 0 Then
                    Set mField_64 = New ADODB.Recordset
                End If
                Set mField_64 = New ADODB.Recordset
                If IsNull(mField_64!acc_code) Then
                    If mField_64 = 0 Then
                        Set mField_64 = New ADODB.Recordset
                    End If
                    If 0 > Len(mField_64!acc_code) Then
                        Set mRsAux = New ADODB.Recordset
                        mRsAux.MoveFirst
                        If mRsAux = 0 Then
                            Set mRsAux = New ADODB.Recordset
                        End If
                        If mField_64 = 0 Then
                            Set mField_64 = New ADODB.Recordset
                        End If
                        Set mRsAux = New ADODB.Recordset
                        If mField_64.EOF Then
                            If mField_64 = 0 Then
                                Set mField_64 = New ADODB.Recordset
                            End If
                        End If
                    End If
                End If
                If mField_64 = 0 Then
                    Set mField_64 = New ADODB.Recordset
                End If
                Set mField_64 = New ADODB.Recordset
                If IsNull(mField_64!acc_code_sl) Then
                    If mField_64 = 0 Then
                        Set mField_64 = New ADODB.Recordset
                    End If
                    If 0 > Len(mField_64!acc_code_sl) Then
                        Set mRsAux = New ADODB.Recordset
                        mRsAux.MoveFirst
                        If mRsAux = 0 Then
                            Set mRsAux = New ADODB.Recordset
                        End If
                        If mField_64 = 0 Then
                            Set mField_64 = New ADODB.Recordset
                        End If
                        Set mRsAux = New ADODB.Recordset
                        If mField_64.EOF Then
                            If mField_64 = 0 Then
                                Set mField_64 = New ADODB.Recordset
                            End If
                        End If
                    End If
                End If
                If mField_64 = 0 Then
                    Set mField_64 = New ADODB.Recordset
                End If
                Set mField_64 = New ADODB.Recordset
                If IsNull(mField_64!acc_code_tc) Then
                    If mField_64 = 0 Then
                        Set mField_64 = New ADODB.Recordset
                    End If
                    If 0 > Len(mField_64!acc_code_tc) Then
                        Set mRsAux = New ADODB.Recordset
                        mRsAux.MoveFirst
                        If mRsAux = 0 Then
                            Set mRsAux = New ADODB.Recordset
                        End If
                        If mField_64 = 0 Then
                            Set mField_64 = New ADODB.Recordset
                        End If
                        Set mRsAux = New ADODB.Recordset
                        If mField_64.EOF Then
                            If mField_64 = 0 Then
                                Set mField_64 = New ADODB.Recordset
                            End If
                        End If
                    End If
                End If
                If mField_64 = 0 Then
                    Set mField_64 = New ADODB.Recordset
                End If
                Set mField_64 = New ADODB.Recordset
                If IsNull(mField_64!acc_code_sl_tc) Then
                    If mField_64 = 0 Then
                        Set mField_64 = New ADODB.Recordset
                    End If
                    If 0 > Len(mField_64!acc_code_sl_tc) Then
                        Set mRsAux = New ADODB.Recordset
                        mRsAux.MoveFirst
                        If mRsAux = 0 Then
                            Set mRsAux = New ADODB.Recordset
                        End If
                        If mField_64 = 0 Then
                            Set mField_64 = New ADODB.Recordset
                        End If
                        mRsAux.Find "Acc_Code = '" & mField_64!acc_code_sl_tc & "'"
                        Set mRsAux = New ADODB.Recordset
                        If mRsAux.EOF Then
                            If mField_64 = 0 Then
                                Set mField_64 = New ADODB.Recordset
                            End If
                        End If
                    End If
                End If
                txt_Name.Text = "Activity - checking with CATMAST"
                Set mField_6c = New ADODB.Recordset
                If Not (mField_6c.RecordCount) Then
                    If mField_6c = 0 Then
                        Set mField_6c = New ADODB.Recordset
                    End If
                    mField_6c.MoveFirst
                    If mField_6c = 0 Then
                        Set mField_6c = New ADODB.Recordset
                    End If
                    If mField_64 = 0 Then
                        Set mField_64 = New ADODB.Recordset
                    End If
                    Set mField_6c = New ADODB.Recordset
                    If mField_6c = 0 Then
                        Set mField_6c = New ADODB.Recordset
                    End If
                    If Not mRsAux.EOF Then
                        If mField_64 = 0 Then
                            Set mField_64 = New ADODB.Recordset
                        End If
                    End If
                End If
                Set mField_70 = New ADODB.Recordset
            Loop
            txt_Name.Text = "Activity - checking with UNITMST"
            If mField_70 = 0 Then
                Set mField_70 = New ADODB.Recordset
            End If
            mField_70.MoveFirst
            Set mRsAux = New ADODB.Recordset
            If mField_64 = 0 Then
                Set mField_64 = New ADODB.Recordset
            End If
            mRsAux.Find "Acc_Code = '" & mField_64!unit_code & "'"
            Set mField_70 = New ADODB.Recordset
            If mField_70 = 0 Then
                Set mField_70 = New ADODB.Recordset
            End If
            If Not mField_70.EOF Then
                Set Me = New ADODB.Recordset
            End If
            Set mField_64 = New ADODB.Recordset
        Loop
        Set mField_6c = New ADODB.Recordset
        Set mField_70 = New ADODB.Recordset
        If mField_64 = 0 Then
            Set mField_64 = New ADODB.Recordset
        End If
        Set Me = New ADODB.Recordset
    End If
End Sub

Private Sub Proc_010ac1a0()
    txt_agentcode.Text = "File - Agent"
    mField_74 = "Select AgentCode,name from AgentMst Where len(trim(AgentCode)) = 0"
    If mField_6c = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "Select AgentCode,name from AgentMst Where len(trim(name)) = 0"
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "select a.AgentCode,name,count(*) AS NOS " & "from Agentmst a " & _
        "group by a.AgentCode, a.name " & "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "select a.AgentCode,name,count(*) AS NOS " & "from Agentmst a " & _
        "group by a.AgentCode, a.name " & "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
End Sub

Private Sub Proc_010ad1b0()
    txt_agentcode.Text = "File - Catagory Master"
    mField_74 = "Select CatNo,Cat_Desc from CatMast Where len(trim(CatNo)) = 0"
    If mField_6c = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set Me = New ADODB.Recordset
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "Select CatNo,Cat_Desc from CatMast Where len(trim(Cat_Desc)) = 0"
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set Me = New ADODB.Recordset
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "select a.CatNo,Cat_Desc,count(*) AS NOS " & "from CatMast a " & _
        "group by a.CatNo,Cat_Desc " & "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "select a.CatNo,Cat_Desc,count(*) AS NOS " & "from CatMast a " & _
        "group by a.CatNo, a.Cat_Desc " & "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
End Sub

Private Sub Proc_010ae210()
    txt_agentcode.Text = "File - Color Master"
    mField_74 = "Select ColorNo,Color_Desc from ColorMst Where len(trim(ColorNo)) = 0"
    If mField_6c = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "Select ColorNo,Color_Desc from ColorMst Where len(trim(Color_Desc)) = 0"
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "select a.ColorNo,Color_Desc,count(*) AS NOS " & "from ColorMst a " & _
        "group by a.ColorNo, a.Color_Desc " & "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    mField_74 = "select a.ColorNo,Color_Desc,count(*) AS NOS " & "from ColorMst a " & _
        "group by a.ColorNo, a.Color_Desc " & "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
End Sub

Private Sub Proc_010af400()
    txt_agentcode.Text = "File - Tax Code"
    mField_74 = "Select TaxCode,Name from TaxCode Where len(trim(TaxCode)) = 0"
    If mField_6c = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "Select TaxCode,Name from TaxCode Where len(trim(TaxCode)) = 0"
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "select a.TaxCode,a.Name,count(*) AS NOS " & "from TaxCode a " & _
        "group by a.TaxCode, a.name " & "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "select a.TaxCode,Name,count(*) AS NOS " & "from TaxCode a " & "group by a.TaxCode, a.name " & _
        "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
End Sub

Private Sub Proc_010b0640()
    txt_agentcode.Text = "File - Unit Master"
    mField_74 = "Select Unit,Name from UnitMst Where len(trim(Unit)) = 0"
    If mField_6c = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Do
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    Loop
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "Select Unit,Name from UnitMst Where len(trim(name)) = 0"
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "select a.Unit,a.Name,count(*) AS NOS " & "from UnitMst a " & "group by a.Unit, a.Name " & _
        "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Do
            Do
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Not Me.EOF Then
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    Set Me = New ADODB.Recordset
                End If
            Loop
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
    mField_74 = "select a.Unit,a.Name,count(*) AS NOS " & "from UnitMst a " & "group by a.unit,a.name " & _
        "having count(*) > 1"
    Set Me = New ADODB.Recordset
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Not Me.EOF Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Not Me.EOF Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
            End If
        Loop
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Close
End Sub

Private Sub Proc_010b1870()
    Dim vVar_104 As Variant
    Dim vVar_1b4 As Variant
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    If mField_44 = 0 Then
        Set mField_44 = New ADODB.Recordset
    End If
    Do
        Do
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            Set mRsAux = New ADODB.Recordset
            If mRsAux = 0 Then
                Set mRsAux = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
            Set mRsAux = New ADODB.Recordset
            Set mField_44 = New ADODB.Recordset
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If 0x4f66c0 <> vVar_1b4 Then
                Set mField_44 = New ADODB.Recordset
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            End If
            Set mField_48 = New ADODB.Recordset
            Set mField_44 = New ADODB.Recordset
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            Do
                If mField_48 = 0 Then
                    Set mField_48 = New ADODB.Recordset
                End If
                Set mField_44 = New ADODB.Recordset
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                Set mField_44 = New ADODB.Recordset
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_48 = 0 Then
                    Set mField_48 = New ADODB.Recordset
                End If
                Do
                    Do
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                    Loop
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    If mField_44 = 0 Then
                        Set mField_44 = New ADODB.Recordset
                    End If
                    If ctl_31c.Value <> "BT = '" & ctl_31c.Value Then
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                    Else
                    End If
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    If mField_44 = 0 Then
                        Set mField_44 = New ADODB.Recordset
                    End If
                    If ctl_31c.Value <> "INF,EFF,Not Match VCHNO," & ctl_31c.Value Then
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                    Else
                    End If
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    If mField_44 = 0 Then
                        Set mField_44 = New ADODB.Recordset
                    End If
                    If ctl_31c.Value <> "INF,EFF,Not Match VCHDATE," & ctl_31c.Value Then
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                        If mField_44 = 0 Then
                            Set mField_44 = New ADODB.Recordset
                        End If
                    Else
                    End If
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    Set mField_48 = New ADODB.Recordset
                Loop
            Loop
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,EFF,Not Match TRAN_TYPE," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,PTH,VchNo not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,PTH,VchDate not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,PTH,Tran_Type not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,PTH,RefNo not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,PTH,RefDate not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,PTH,Acc_Code not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
            Set mField_44 = New ADODB.Recordset
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "BT = '" & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,PTL,VchNo not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            Set Me = New ADODB.Recordset
            Set mField_44 = New ADODB.Recordset
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ('IAT', '__vbaVarCat') = 0 Then
                Set __vbaVarCat = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,BILLHIST,Record > 1," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,BILLHIST,VchNo not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,BILLHIST,VchDate not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,BILLHIST,Tran_Type not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
            If ctl_31c.Value <> "INF,BILLHIST,RefNo not match," & ctl_31c.Value Then
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set mField_54 = New ADODB.Recordset
            Set Me = New ADODB.Recordset
            If IsNull(ctl_31c) Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If IsNull(0) Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Format(vVar_104, "yyyymmdd") > Format(0, "yyyymmdd") Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If 0 <= 0 Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If "JV" <> 0 Then
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                Else
                End If
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If "D" <> "INF,,Tran_Amt  - Zero Amount," & "'" Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If IsNull(0) Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If IsNull(0) Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
                If mField_44 = 0 Then
                    Set mField_44 = New ADODB.Recordset
                End If
            End If
            If mField_44 = 0 Then
                Set mField_44 = New ADODB.Recordset
            End If
        Loop
    Loop
End Sub

Private Sub Proc_010bdf60()
    If mField_48 = 0 Then
        Set mField_48 = New ADODB.Recordset
    End If
    If mField_48 = 0 Then
        Set mField_48 = New ADODB.Recordset
    End If
    If mField_48 < 0 Then
        Do
            Do
                Set mField_48 = New ADODB.Recordset
                Set mRsAux = New ADODB.Recordset
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                Set mRsAux = New ADODB.Recordset
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If 0x4f2078 <> ctl_31c.Value Then
                    Set Me = New ADODB.Recordset
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If ctl_31c.Value <> "BT = '" & ctl_31c.Value Then
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                    Else
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If ctl_31c.Value <> "EFF,INF,Missmatch - Vchno," & ctl_31c.Value Then
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                        If Me = 0 Then
                            Set Me = New ADODB.Recordset
                        End If
                    Else
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mRsAux = 0 Then
                    Set mRsAux = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set mRsAux = New ADODB.Recordset
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If ('IAT', '__vbaVarCat') = 0 Then
                    Set __vbaVarCat = New ADODB.Recordset
                Else
                End If
                Set Me = New ADODB.Recordset
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                If ctl_31c.Value <> "EFF,BILLHIST,Missing record from BILLHIST," & ctl_31c.Value Then
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                Else
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                If ctl_31c.Value <> "EFF,BILLHIST,Missmatch - Acc_Code," & ctl_31c.Value Then
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                    If Me = 0 Then
                        Set Me = New ADODB.Recordset
                    End If
                Else
                End If
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                Set mField_54 = New ADODB.Recordset
                Do
                    Set mField_54 = New ADODB.Recordset
                    Set mField_44 = New ADODB.Recordset
                    If mField_44 = 0 Then
                        Set mField_44 = New ADODB.Recordset
                    End If
                    If mField_44 = 0 Then
                        Set mField_44 = New ADODB.Recordset
                    End If
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    If ctl_31c.Value <> "EFF,BILLHIST,Missmatch - Tran_amt," & ctl_31c.Value Then
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                    End If
                    Set mField_48 = New ADODB.Recordset
                    If 0 <= ctl_31c.Value Then
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                        If mField_48 = 0 Then
                            Set mField_48 = New ADODB.Recordset
                        End If
                    End If
                Loop
                If ('IAT', '__vbaVarCat') = 0 Then
                    Set __vbaVarCat = New ADODB.Recordset
                End If
                If mField_48 = 0 Then
                    Set mField_48 = New ADODB.Recordset
                End If
                If "D" <> "EFF,BILLHIST,Duplicate Record found in BILLHIST," & ctl_31c.Value & "'" Then
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                    If mField_48 = 0 Then
                        Set mField_48 = New ADODB.Recordset
                    End If
                Else
                End If
                Set mField_44 = New ADODB.Recordset
                Set mField_48 = New ADODB.Recordset
            Loop
        Loop
    End If
End Sub

Private Sub Proc_010c3660()
    Set mField_54 = New ADODB.Recordset
    If mField_54 = 0 Then
        Set mField_54 = New ADODB.Recordset
    End If
    Do
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        mField_88 = 65535
        Set mField_54 = New ADODB.Recordset
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        Set Me = New ADODB.Recordset
        Set mField_54 = New ADODB.Recordset
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BILLHIST,INF,Invalid Record or Missing From Inf," & ctl_31c Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        Else
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BILLHIST,INF,Not Match - Vchno," & ctl_31c Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        Else
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BILLHIST,INF,Not Match - VchDate," & ctl_31c Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        Else
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BILLHIST,INF,Not Match - Tran_Type," & ctl_31c Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        Else
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BILLHIST,INF,Not Match - RefNo," & ctl_31c Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        Else
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BILLHIST,INF,Not Match - RefDate," & ctl_31c Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        Else
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        Set mField_44 = New ADODB.Recordset
        If ctl_31c <> "BILLHIST,INF,Not Match - Acc_Code," & ctl_31c Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        End If
        Set mField_48 = New ADODB.Recordset
        Set mField_54 = New ADODB.Recordset
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_48 = 0 Then
            Set mField_48 = New ADODB.Recordset
        End If
        If mField_48 = 0 Then
            Set mField_48 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        If mField_54 = 0 Then
            Set mField_54 = New ADODB.Recordset
        End If
        Set -2988 = New ADODB.Recordset
        Do
            Do
                If -2988 = 0 Then
                    Set -2988 = New ADODB.Recordset
                End If
                If -2988 = 0 Then
                    Set -2988 = New ADODB.Recordset
                End If
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                If mField_48 = 0 Then
                    Set mField_48 = New ADODB.Recordset
                End If
                If mField_54 = 0 Then
                    Set mField_54 = New ADODB.Recordset
                End If
                Set mField_48 = New ADODB.Recordset
            Loop
        Loop
        If -1 = 0 Then
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
            If mField_54 = 0 Then
                Set mField_54 = New ADODB.Recordset
            End If
        End If
        Set mField_44 = New ADODB.Recordset
        If mField_48 = 0 Then
            Set mField_48 = New ADODB.Recordset
        End If
        If mField_88 <> 0 Then
            Set mField_48 = New ADODB.Recordset
            Set Me = New ADODB.Recordset
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If ctl_31c <> "BT = '" & ctl_31c Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Else
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If ctl_31c <> "BILLHIST,EFF,Not Match Acc_Code in EFF," & ctl_31c Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            Set mField_54 = New ADODB.Recordset
        End If
        Set mField_54 = New ADODB.Recordset
    Loop
End Sub

Private Sub Proc_010c8fb0()
    Dim vVar_84 As Variant
    Set mField_58 = New ADODB.Recordset
    Do
        Set mField_58 = New ADODB.Recordset
        Set mField_6c = New ADODB.Recordset
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        mField_88 = 65535
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set mField_70 = New ADODB.Recordset
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set mField_5c = New ADODB.Recordset
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If mField_5c = 0 Then
            Set mField_5c = New ADODB.Recordset
        End If
        If mField_5c = 0 Then
            Set mField_5c = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BT = '" & ctl_31c Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "PAYHIST,INF,Not Match - Tran_Type," & ctl_31c Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "PAYHIST,INF,Not Match - VchNo," & ctl_31c Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "PAYHIST,INF,Not Match - VchDate," & ctl_31c Then
            Set mField_48 = New ADODB.Recordset
            Set Me = New ADODB.Recordset
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_48 = 0 Then
                Set mField_48 = New ADODB.Recordset
            End If
        End If
        If mField_88 <> 0 Then
            If mField_70 = 0 Then
                Set mField_70 = New ADODB.Recordset
            End If
            If mField_70 = 0 Then
                Set mField_70 = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_70 = 0 Then
                Set mField_70 = New ADODB.Recordset
            End If
            If ctl_31c <> "PAYHIST,EFF,Not Match - Acc_Code," & ctl_31c Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Else
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If mField_70 = 0 Then
                Set mField_70 = New ADODB.Recordset
            End If
            If ctl_31c <> "PAYHIST,INF,Not Match - Sales RefNo," & ctl_31c Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If ctl_31c <> "PAYHIST,INF,Not Match - Sales RefDate," & ctl_31c Then
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            End If
        End If
        If mField_5c = 0 Then
            Set mField_5c = New ADODB.Recordset
        End If
        If mField_70 = 0 Then
            Set mField_70 = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "BT = '" & ctl_31c Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "PAYHIST,BILLHIST,Not Match - VchDate," & ctl_31c Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If ctl_31c <> "PAYHIST,BILLHIST,Not Match - Bill_Amt," & ctl_31c Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If 0 > vVar_84 Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If mField_6c = 0 Then
            Set mField_6c = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If 0 > ctl_31c Then
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
            If Me = 0 Then
                Set Me = New ADODB.Recordset
            End If
        Else
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set mField_58 = New ADODB.Recordset
    Loop
End Sub

Private Sub Proc_010cfce0()
    Dim sVar_1c As String
    mField_74 = "select * from OpBill where (bt+Tran_Type) not in (select BT+Tran_type from TranType)"
    If mField_60 = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me < 0 Then
        Do
            Do
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Loop
        Loop
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        mField_74 = "select * from OpPayHist where (bt+Tran_Type) not in (select BT+Tran_type from TranType)"
        Set Me = New ADODB.Recordset
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Do
            Do
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
            Loop
        Loop
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        mField_74 = "select * from AccMst"
        Set Me = New ADODB.Recordset
        mField_74 = "select * from OpBill"
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        mField_74 = "select * from OpPayHist"
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Set mField_60 = New ADODB.Recordset
        If mField_60 = 0 Then
            Set mField_60 = New ADODB.Recordset
        End If
        Do
            Do
                Set mField_60 = New ADODB.Recordset
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If 0x5041f8 <> Left(0, 1) Then
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                Else
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If gSeries >= 0 Then
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set mField_60 = New ADODB.Recordset
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If 0 <= 0 Then
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
            Loop
        Loop
        Set mField_5c = New ADODB.Recordset
        If mField_5c = 0 Then
            Set mField_5c = New ADODB.Recordset
        End If
        Do
            Do
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If 0x5041f8 <> Left(0, 1) Then
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                Else
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If 0x5041f8 <> Left(0, 1) Then
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                Else
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If gSeries >= 0 Then
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                Else
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set mField_5c = New ADODB.Recordset
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If 0 <= 0 Then
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                Else
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If 0 < "OPBILLHIST,,Total Account = 0," Then
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                    If mField_5c = 0 Then
                        Set mField_5c = New ADODB.Recordset
                    End If
                Else
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
            Loop
        Loop
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Do
            Do
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set Me = New ADODB.Recordset
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                If Me = 0 Then
                    Set Me = New ADODB.Recordset
                End If
                Set mField_60 = New ADODB.Recordset
                Set Me = New ADODB.Recordset
                Set mField_60 = New ADODB.Recordset
                If mField_60 = 0 Then
                    Set mField_60 = New ADODB.Recordset
                End If
                Do
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    Set mField_60 = New ADODB.Recordset
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                    If mField_60 = 0 Then
                        Set mField_60 = New ADODB.Recordset
                    End If
                Loop
            Loop
            If mField_60 = 0 Then
                Set mField_60 = New ADODB.Recordset
            End If
            Set mField_5c = New ADODB.Recordset
            Set Me = New ADODB.Recordset
            Set mField_5c = New ADODB.Recordset
            If mField_5c = 0 Then
                Set mField_5c = New ADODB.Recordset
            End If
            Do
                Set mField_5c = New ADODB.Recordset
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
                If mField_5c = 0 Then
                    Set mField_5c = New ADODB.Recordset
                End If
            Loop
        Loop
        If mField_5c = 0 Then
            Set mField_5c = New ADODB.Recordset
        End If
        Set Me = New ADODB.Recordset
        sVar_1c = "C"
    End If
End Sub

Private Sub QueryData_10d6300()
    Dim vVar_18c As Variant
    If mField_68 = 0 Then
        Set Me = New ADODB.Recordset
    End If
    Me.Open "Select * From Diagnosis where code <> 'A0001'", gCon, adOpenDynamic, adLockOptimistic
    If Me = 0 Then
        Set Me = New ADODB.Recordset
    End If
    If Me.RecordCount > 0 Then
        If Me = 0 Then
            Set Me = New ADODB.Recordset
        End If
        Me.MoveFirst
        Do
            If Not vVar_18c.EOF Then
                If mField_68 = 0 Then
                    Set mField_68 = New ADODB.Recordset
                End If
                If mField_68 = 0 Then
                    Set mField_68 = New ADODB.Recordset
                End If
                mField_68.MoveNext
            End If
        Loop
    End If
    Set __vbaObjSet = New ADODB.Recordset
    ('IAT', '__vbaObjSet').Close
End Sub
