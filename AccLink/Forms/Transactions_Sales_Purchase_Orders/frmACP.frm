VERSION 5.00
Begin VB.Form frmACP
   Caption         =   "frmACP"
End
Attribute VB_Name = "frmACP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmACP (Forms/Transactions_Sales_Purchase_Orders/frmACP.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 13)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_66 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_11f1eb0()
    Dim rs_18 As ADODB.Recordset
    Call Proc_00703b80()
    mField_58 = "select * from  AgentMst Order By Name"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from  AgentMst Order By Name", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_18.EOF Then
            rs_18.MoveNext
        End If
    Loop
    mField_7c = 0x47ae147b
    mField_80 = 0x3f947ae1
End Sub

Private Sub DeleteRecord_11f28a0()
    Dim sVar_80 As String
    Dim sVar_88 As String
    Dim sVar_90 As String
    Dim sVar_98 As String
    mField_58 = "delete from ldr2"
    mField_58 = "select * from ldr2"
    Call OpenRecordset(mField_44, "select * from ldr2")
    Do
        mField_64 = mField_60
    Loop
    mField_58 = "select acc_code,name from accmst"
    Call OpenRecordset(mRs, "select acc_code,name from accmst")
    mField_58 = "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
        "where a.comm_paid = 'Y' " & "  and (a.bt = 'SL' or a.bt = 'PU') " & _
        "  and format(a.comm_paid_date,'yyyymmdd') between '" & Format(ctl_300.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_2fc.Text, "yyyymmdd") & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' and '" & Format(ctl_304.Text, "yyyymmdd") & "' " & _
        "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & _
        "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"
    mField_58 = "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
        "where (a.comm_paid <> 'Y' or a.comm_paid is null) " & "  and (a.bt = 'SL' or a.bt = 'PU') " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "  and a.agentcode = b.itemcode " & _
        "  and a.agentcode = c.agentcode " & "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"
    If ctl_304 <> 0 Then
        mField_58 = "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
            Format(ctl_304.Text, "yyyymmdd") & "' " & "  and (a.bt = 'SL' or a.bt = 'PU') " & _
            "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & _
            "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"
    End If
    Call OpenRecordset(mRsAux, "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "  and (a.bt = 'SL' or a.bt = 'PU') " & _
        "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & _
        "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno")
    sVar_80 = 0x555d3c
    Call GetPrintSetup()
    mField_5c = 0x555d3c
    Do
        Do
            mField_58 = "select * from billhist " & "where bt = '" & "-" & "' " & "  and id_no = '" & _
                "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
                "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' "
            Call OpenRecordsetCon(mSql, "select * from billhist " & "where bt = '" & "-" & "' " & _
                "  and id_no = '" & "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
                "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & _
                "' ", gCon)
            mField_58 = "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
                "From PTHL, AddOns " & "WHERE PTHL.bt = '" & "-" & "' " & "  and PTHL.id_no = '" & _
                "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
                "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
                "  and PTHL.AddOns=AddOns.ADDONS " & _
                "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "
            Call OpenRecordset(mField_48, "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
                "From PTHL, AddOns " & "WHERE PTHL.bt = '" & "-" & "' " & "  and PTHL.id_no = '" & _
                "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
                "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
                "  and PTHL.AddOns=AddOns.ADDONS " & _
                "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
        Loop
        mField_58 = "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
            "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & "-" & "' " & "  and PTHL1.id_no = '" & _
            "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
            "  and PTHL1.AddOns=AddOns1.ADDONS " & _
            "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"
        Call OpenRecordset(mField_48, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
            "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & "-" & "' " & "  and PTHL1.id_no = '" & _
            "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
            "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
            "  and PTHL1.AddOns=AddOns1.ADDONS " & _
            "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    Loop
    mField_58 = "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & "-" & "' " & "  and PTLL.id_no = '" & _
        "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
        "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "
    Call OpenRecordset(mField_4c, "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & "-" & "' " & "  and PTLL.id_no = '" & _
        "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' " & _
        "  and PTLL.AddOns=AddOns.ADDONS " & "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per ")
    sVar_80 = "######0.00"
    Call Proc_00705fd0()
    sVar_88 = "######0.00"
    Call Proc_00705fd0()
    sVar_90 = "######0.00"
    Call Proc_00705fd0()
    sVar_80 = "######0.00"
    Call Proc_00705fd0()
    sVar_88 = "######0.00"
    Call Proc_00705fd0()
    sVar_90 = "######0.00"
    Call Proc_00705fd0()
    sVar_98 = "######0.00"
    Call Proc_00705fd0()
    mField_58 = "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "  and (a.bt = 'DN' or a.bt = 'CN') " & _
        "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & "  and a.agentcode = " & _
        ctl_308.Text & " " & "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno"
    Call OpenRecordset(mRsCheck, "select a.*,c.name,c.comm_per " & "from pth a, ldr2 b, agentmst c " & _
        "where format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "  and (a.bt = 'DN' or a.bt = 'CN') " & _
        "  and a.agentcode = b.itemcode " & "  and a.agentcode = c.agentcode " & "  and a.agentcode = " & _
        ctl_308.Text & " " & "order by c.name,format(a.vchdate,'yyyymmdd'),a.vchno")
    Do
        sVar_80 = "######0.00"
        Call Proc_00705fd0()
    Loop
    sVar_80 = "######0.00"
    Call Proc_00705fd0()
    sVar_88 = "######0.00"
    Call Proc_00705fd0()
    sVar_90 = "######0.00"
    Call Proc_00705fd0()
    mField_58 = "select a.* from eff a, accmst b " & "where a.acc_code = b.acc_code " & "  and b.name = '" & _
        ctl_308.Text & "' " & "  and a.bt = 'JV' " & "  And a.dbcr = 'D' " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    Call OpenRecordset(mField_54, "select a.* from eff a, accmst b " & "where a.acc_code = b.acc_code " & _
        "  and b.name = '" & ctl_308.Text & "' " & "  and a.bt = 'JV' " & "  And a.dbcr = 'D' " & _
        "  and format(a.vchdate,'yyyymmdd') between '" & Format(ctl_308.Text, "yyyymmdd") & "' and '" & _
        Format(ctl_304.Text, "yyyymmdd") & "' " & "order by format(a.vchdate,'yyyymmdd'),a.vchno")
    Do
        sVar_80 = "######0.00"
        Call Proc_00705fd0()
    Loop
    sVar_80 = "######0.00"
    Call Proc_00705fd0()
    sVar_80 = "######0.00"
    Call Proc_00705fd0()
    mField_66 = mRsAux
    sVar_80 = "######0.00"
    Call Proc_00705fd0()
    sVar_80 = "#######0.00"
    Call Proc_00705fd0()
End Sub
