VERSION 5.00
Begin VB.Form frmACE
   Caption         =   "frmACE"
   Begin MSComctlLib.ListView lvw_314
   End
   Begin VB.CommandButton cmd_318
   End
   Begin VB.ComboBox cbo_31c
   End
   Begin MSComctlLib.ListView lvw_324
   End
   Begin MSComctlLib.ProgressBar prg_330
   End
   Begin VB.TextBox txt_340
   End
   Begin VB.TextBox txt_comm_paid_date
   End
   Begin VB.TextBox txt_comm_per
   End
   Begin VB.TextBox txt_34c
   End
   Begin VB.TextBox txt_comm_paid_date_354
   End
End
Attribute VB_Name = "frmACE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmACE (Forms/Transactions_Sales_Purchase_Orders/frmACE.frm)
' SQL/ADO Procs : 6 (Total Procedures in Binary: 27)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_62 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6a As Variant
Private mField_6c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_11879a0()
    Dim sVar_20 As String
    mField_4c = "select * from pth " & "where agentcode = " & mRs!agentcode & " " & "  and bt = '" & _
        IIf(8, "PU", "SL") & "' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' and'" & Format(ctl_304.Text, "yyyymmdd") & "' "
    mField_4c = "select * from pth " & "where agentcode = " & mRs!agentcode & " " & "  and bt = '" & _
        IIf(8, "PU", "SL") & "' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' and'" & Format(ctl_304.Text, "yyyymmdd") & "' " & _
        "  and comm_paid <> 'Y' "
    mField_4c = "select * from pth " & "where agentcode = " & mRs!agentcode & " " & "  and bt = '" & _
        IIf(8, "PU", "SL") & "' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' and'" & Format(ctl_304.Text, "yyyymmdd") & "' " & _
        "  and comm_paid <> 'Y' " & "order by format(vchdate,'yyyymmdd'),vchno"
    Call OpenRecordsetCon(mRsAux, "select * from pth " & "where agentcode = " & mRs!agentcode & " " & _
        "  and bt = '" & IIf(8, "PU", "SL") & "' " & "  and format(vchdate,'yyyymmdd') between '" & _
        Format(ctl_308.Text, "yyyymmdd") & "' and'" & Format(ctl_304.Text, "yyyymmdd") & "' " & _
        "  and comm_paid <> 'Y' " & "order by format(vchdate,'yyyymmdd'),vchno", gCon)
    txt_comm_paid_date_354.WindowTitle = 1
    txt_comm_paid_date_354.Value = "VCH NO"
    txt_comm_paid_date_354.Value = "VCH Date"
    txt_comm_paid_date_354.Value = "Party Name"
    txt_comm_paid_date_354.Value = "Qty."
    txt_comm_paid_date_354.Value = "Good - Disc"
    txt_comm_paid_date_354.Value = "Rec.Amt"
    txt_comm_paid_date_354.Value = "PENDING"
    txt_comm_paid_date_354.Value = "Paid"
    txt_comm_paid_date_354.Value = "Paid DT."
    txt_comm_paid_date_354.Value = 0x4f783c
    txt_comm_paid_date_354.Value = "ID_NO"
    txt_comm_paid_date_354.Value = "COMM.AMT"
    txt_comm_paid_date_354.Value = 1000
    txt_comm_paid_date_354.Value = 2000
    txt_comm_paid_date_354.Value = 1000
    txt_comm_paid_date_354.Value = 800
    txt_comm_paid_date_354.Value = 1200
    txt_comm_paid_date_354.Value = 0
    txt_comm_paid_date_354.Value = 1200
    txt_comm_paid_date.Text = "N"
    Do
        mRsCheck.MoveFirst
        mField_4c = "select * from billhist " & "where bt = '" & mRsAux!acc_code & "' " & "  and id_no = '" & _
            "PU" & "' "
        Call OpenRecordsetCon(mRsTemp, "select * from billhist " & "where bt = '" & mRsAux!acc_code & "' " & _
            "  and id_no = '" & "PU" & "' ", gCon)
        mField_4c = "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
            "From PTHL, AddOns " & "WHERE PTHL.bt = '" & mRsAux!acc_code & "' " & "  and PTHL.id_no = '" & _
            "PU" & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
            "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per "
        Call OpenRecordset(mField_44, "SELECT AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per,sum(PTHL.Amount) AS Amount " & _
            "From PTHL, AddOns " & "WHERE PTHL.bt = '" & mRsAux!acc_code & "' " & "  and PTHL.id_no = '" & _
            "PU" & "' " & "  and PTHL.AddOns=AddOns.ADDONS " & _
            "GROUP BY AddOns.AddOns, AddOns.NAME,PTHL.type,pthl.per ")
    Loop
    mField_4c = "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & mRsAux!acc_code & "' " & "  and PTHL1.id_no = '" & _
        "PU" & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per"
    Call OpenRecordset(mField_44, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & mRsAux!acc_code & "' " & "  and PTHL1.id_no = '" & _
        "PU" & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    mField_6c = "SELECT AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per,sum(PTLL.Amount) AS Amount " & _
        "From PTLL, AddOns " & "WHERE PTLL.bt = '" & mRsAux!acc_code & "' " & "  and PTLL.id_no = '" & "PU" & _
        "' " & "  and PTLL.AddOns=AddOns.ADDONS " & _
        "GROUP BY AddOns.AddOns, AddOns.NAME,PTLL.type,ptll.per "
    Call OpenRecordset(mField_48, "SELECT AddOns1.AddOns , AddOns1.NAME,PTHL1.type,pthl1.per,sum(PTHL1.Amount) AS Amount " & _
        "From PTHL1, AddOns1 " & "WHERE PTHL1.bt = '" & mRsAux!acc_code & "' " & "  and PTHL1.id_no = '" & _
        "PU" & "' " & "  and PTHL1.AddOns=AddOns1.ADDONS " & _
        "GROUP BY AddOns1.AddOns, AddOns1.NAME,PTHL1.type,pthl1.per")
    txt_comm_paid_date_354.WindowTitle = txt_comm_paid_date_354.WindowTitle
    txt_comm_paid_date_354.Value = 300
    txt_comm_paid_date_354.Value = mRsAux!VchNo
    txt_comm_paid_date_354.Value = Format(mRsAux!vchdate, "dd/mm/yy")
    txt_comm_paid_date_354.Value = mRsCheck!Name
    txt_comm_paid_date_354.Value = Format(mRsAux!tran_qty, "#####0.000")
    txt_comm_paid_date_354.Value = Format((mRsAux!goodamt - (((mSql + mRsAux!acc_code) + mRsAux!acc_code) + mRsAux!acc_code)), "######0.00")
    txt_comm_paid_date_354.Value = Format(mRsTemp!adj_amt, "######0.00")
    txt_comm_paid_date_354.Value = Format(Val(txt_comm_paid_date_354.Value), "######0.00")
    If "Y" = mRsAux!comm_paid Then
        Do
            If txt_comm_paid_date_354 <= txt_comm_paid_date_354 Then
                mField_60 = -1892
            End If
        Loop
    End If
    txt_comm_paid_date_354.Value = ""
    If IsNull(mRsAux!comm_paid_date) Then
        txt_comm_paid_date_354.Value = ""
    Else
        txt_comm_paid_date_354.Value = Format(mRsAux!comm_paid_date, "dd/mm/yyyy")
    End If
    txt_comm_paid_date_354.Value = mRsAux!bt
    txt_comm_paid_date_354.Value = mRsAux!id_no
    txt_comm_paid_date_354.Value = Format(((Val(txt_comm_paid_date_354.Value) * mRs!comm_per) / 100), "#####0.00")
    txt_comm_paid_date.Text = Format(Val(txt_comm_paid_date_354.Value), "######0.00")
    mRsAux.MoveNext
    MsgBox "No Data For Display", 64, "Message"
    txt_340.Text = "TOTAL COMM.AMOUNT FOR AVOVE PAID BILL  =  " & _
        Format(Val(txt_comm_paid_date_354.Value), "######0.00")
    sVar_20 = "00011100001"
    Call Proc_00706fc0()
End Sub

Private Sub Proc_0118d460()
    If Not ("" = Trim(ctl_350)) Then
        mRs.MoveFirst
        MsgBox "Please Select Agent From List", 64, "Message"
        txt_comm_per.Text = "Comm.Per => " & Format(Val(ctl_350!comm_per), "##0.00")
    End If
End Sub

Private Sub PrintReport_118e920()
    Dim sVar_18 As String
    Call Proc_00703b80()
    mField_4c = "SELECT bt, vchno, tran_type, sum(tran_qty) AS tran_qty " & "From ptl " & _
        "GROUP BY bt, vchno, tran_type"
    mField_4c = "select Acc_code,name from accmst " & "order by name"
    Call OpenRecordsetCon(mRsCheck, "select Acc_code,name from accmst " & "order by name", gCon)
    mField_4c = "select * from agentmst order by name"
    Call OpenRecordsetCon(mRs, "select * from agentmst order by name", gCon)
    ctl_350.ReportFileName = "Agentcode"
    sVar_18 = "00000000001"
    Call Proc_00706fc0()
End Sub

Private Sub Proc_01191320()
    Dim sVar_14 As String
    sVar_14 = "00000000001"
    Call Proc_00706fc0()
    txt_comm_paid_date_354.WindowTitle = 1
End Sub

Private Sub SaveRecord_1191500()
    Dim sVar_1c As String
    Dim vVar_48 As Variant
    If 1 = 1 Then
        MsgBox "Payment Date Not Assign To All Selected Bill" & txt_comm_paid_date_354.Value & _
            "DATA NOT SAVED", 64, "Message"
    Else
        Do
            If 1 <= vVar_48 Then
                mField_4c = "bt = '" & txt_comm_paid_date_354.Value & "' and id_no = '" & _
                    txt_comm_paid_date_354.Value & "' "
                mRsAux.Filter = "bt = '" & txt_comm_paid_date_354.Value & "' and id_no = '" & _
                    txt_comm_paid_date_354.Value & "' "
                If Not mRsAux.EOF Then
                    mRsAux!comm_paid = "Y"
                    If txt_comm_paid_date_354.Value <> "" Then
                        mRsAux!comm_paid_date = txt_comm_paid_date_354.Value
                    End If
                    mRsAux!comm_paid = "N"
                    mRsAux!comm_paid_date = "comm_paid"
                    mRsAux.Update
                End If
            End If
        Loop
    End If
    sVar_1c = "00000000001"
    Call Proc_00706fc0()
    txt_comm_paid_date_354.WindowTitle = 1
End Sub

Private Sub Proc_011935b0()
    Dim sVar_30 As String
    Dim sVar_3c As String
    Dim sVar_48 As String
    Dim sVar_54 As String
    Dim sVar_60 As String
    Dim sVar_70 As String
    Dim vVar_30 As Variant
    sVar_30 = 0x555d3c
    Call GetPrintSetup()
    mField_64 = vVar_30
    mField_60 = 1
    Do
        If 2 <= 2 Then
            If txt_comm_paid_date_354.Value <> "" Then
                sVar_3c = "#####0.000"
                Call Proc_00705fd0()
                sVar_48 = "######0.00"
                Call Proc_00705fd0()
                sVar_54 = "######0.00"
                Call Proc_00705fd0()
                sVar_60 = "######0.00"
                Call Proc_00705fd0()
                sVar_70 = "######0.00"
                Call Proc_00705fd0()
                mField_68 = Val(txt_comm_paid_date_354.Value)
            End If
            mField_60 = 1
        End If
    Loop
    sVar_30 = "######0.00"
    Call Proc_00705fd0()
End Sub
