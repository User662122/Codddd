VERSION 5.00
Begin VB.Form frmSaleBill
   Caption         =   "frmSaleBill"
End
Attribute VB_Name = "frmSaleBill"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSaleBill (Forms/Transactions_Sales_Purchase_Orders/frmSaleBill.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 11)
' =============================================================================

Private mField_54 As Variant
Private mField_68 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mRs As ADODB.Recordset
Private mSql As String

Public Sub PrintBill(ByRef pArg1 As Variant)
    Dim rs_28 As ADODB.Recordset
    Dim rs_38 As ADODB.Recordset
    Dim rs_3c As ADODB.Recordset
    Dim rs_48 As ADODB.Recordset
    Dim rs_6c As ADODB.Recordset
    Dim rs_70 As ADODB.Recordset
    Dim sSql_80 As String
    Dim sVar_94 As String
    Dim sVar_98 As String
    Dim sVar_9c As String
    Dim sVar_a4 As String
    sSql_80 = "select * from company"
    Set rs_3c = New ADODB.Recordset
    Call OpenRecordset(rs_3c, "select * from company")
    Set rs_48 = New ADODB.Recordset
    Call OpenRecordset(rs_48, "select * from INF WHERE INF.ID_NO='" & pArg1 & "' AND INF.BT='SL'")
    Set rs_70 = New ADODB.Recordset
    Call OpenRecordset(rs_70, " SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & _
        " FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & " WHERE PTL.BT='SL' AND PTL.ID_NO='" & _
        pArg1 & "'")
    Set rs_38 = New ADODB.Recordset
    Call OpenRecordset(rs_38, "SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount " & _
        " FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns " & _
        " WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 )AND PTHL.AddOns=[AddOns].[ADDONS]" & _
        " AND PTHL.BT='SL' and  PTHL.ID_NO='" & pArg1 & "'")
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Set rs_28 = New ADODB.Recordset
    Call OpenRecordset(rs_28, "select name,address_1,address_2,address_3,city from AccMst a,addr b " & _
        " where a.acc_code=b.acc_code and a.acc_code='" & rs_48!acc_code & "'")
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    Set rs_6c = New ADODB.Recordset
    Call OpenRecordset(rs_6c, "select name from AgentMst " & " where AgentCode=" & rs_48!AgentCode)
    sVar_94 = "| |Shree Ganeshaya Namah| |"
    sVar_94 = "(Issue Under Rule 11 of C.Excise Rules 2002)"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_98 = "Original for Buyer"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_98 = "Duplicate for Transporter"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_98 = "Triplicate for Assessee"
    sVar_94 = "|------------------------------------------------------------------------------|"
    sVar_94 = "|Range :"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_9c = "Div :"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_a4 = "|Invoice No.:"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = "|COLLECTORATE :"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_9c = "|Invoice Dt.:"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = "|Reg No. :"
    sVar_98 = "|Challan No.:"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = 0x5146cc
    sVar_98 = "|Challan Dt.:"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = "|------------------------------------------------------------------------------|"
    sVar_94 = 0x5146cc
    sVar_98 = "|Dt & Time Of Prep:"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = 0x5146cc
    sVar_98 = "|Dt & Time Of Remv:"
    sVar_94 = "|Chap. Heading :"
    sVar_98 = "|Vehicle No.:"
    sVar_94 = 0x5146cc
    sVar_98 = "|L.R. No.:"
    sVar_94 = "|---------------------------------------"
    sVar_98 = "|Transport:"
    If rs_6c = 0 Then
        Set rs_6c = New ADODB.Recordset
    End If
    If rs_6c = 0 Then
        Set rs_6c = New ADODB.Recordset
    End If
    sVar_94 = "|Broker :"
    sVar_9c = "|Sold Against:"
    sVar_94 = "|------------------------------------------------------------------------------|"
    sVar_94 = "Sold/Transfered to :"
    sVar_98 = "Sold/Transfered to :"
    If rs_28 = 0 Then
        Set rs_28 = New ADODB.Recordset
    End If
    If rs_28 = 0 Then
        Set rs_28 = New ADODB.Recordset
    End If
    sVar_94 = 0x5146cc
    sVar_98 = 0x5146cc
    sVar_94 = 0x5146cc
    sVar_98 = 0x5146cc
    sVar_94 = 0x5146cc
    sVar_98 = 0x5146cc
    sVar_94 = "|------------------------------------------------------------------------------|"
    If rs_70 = 0 Then
        Set rs_70 = New ADODB.Recordset
    End If
    rs_70.MoveFirst
    Do
        Do
            If rs_70 = 0 Then
                Set rs_70 = New ADODB.Recordset
            End If
            If Not rs_70.EOF Then
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
                If rs_70 = 0 Then
                    Set rs_70 = New ADODB.Recordset
                End If
            End If
        Loop
    Loop
    sVar_94 = "|------------------------------------------------------------------------------|"
    Do
        If rs_38 = 0 Then
            Set rs_38 = New ADODB.Recordset
        End If
        If Not rs_38.EOF Then
            If rs_38 = 0 Then
                Set rs_38 = New ADODB.Recordset
            End If
            If 1 = rs_38!addons Then
                If rs_38 = 0 Then
                    Set rs_38 = New ADODB.Recordset
                End If
                If rs_38!amount < 0 Then
                    If 2 = rs_38!addons Then
                        If rs_38 = 0 Then
                            Set rs_38 = New ADODB.Recordset
                        End If
                    Else
                        If 3 = rs_38!addons Then
                            If rs_38 = 0 Then
                                Set rs_38 = New ADODB.Recordset
                            End If
                        Else
                            If 4 = rs_38!addons Then
                                Set rs_38 = New ADODB.Recordset
                            Else
                                Set rs_38 = New ADODB.Recordset
                            End If
                        End If
                    End If
                End If
            End If
            If rs_38 = 0 Then
                Set rs_38 = New ADODB.Recordset
            End If
            rs_38.MoveNext
        End If
    Loop
    sVar_94 = "| On Account Of "
    sVar_98 = "| Vatav   "
    sVar_94 = 0x5146cc
    sVar_98 = "| Dalali     "
    sVar_94 = 0x5146cc
    sVar_98 = "| Weight Ver "
    sVar_94 = 0x5146cc
    sVar_98 = "| Other Add  "
    sVar_94 = 0x5146cc
    sVar_98 = "| B.E.D      "
    sVar_94 = 0x5146cc
    sVar_98 = "| S.E.D.     "
    sVar_94 = 0x5146cc
    sVar_98 = "| A.E.D.     "
    sVar_94 = "|------------------------------------------------------------------------------|"
    sVar_94 = "| Due days      "
    sVar_98 = " Total Payable"
    sVar_94 = "|------------------------------------------------------------------------------|"
    sVar_94 = "| Inv Amt In Word"
    sVar_94 = "| Exc. Duty In Word"
    sVar_94 = "|------------------------------------------------------------------------------|"
    sVar_94 = 0x5146cc
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    If rs_70 = 0 Then
        Set rs_70 = New ADODB.Recordset
    End If
    If rs_38 = 0 Then
        Set rs_38 = New ADODB.Recordset
    End If
    If rs_28 = 0 Then
        Set rs_28 = New ADODB.Recordset
    End If
    If rs_6c = 0 Then
        Set rs_6c = New ADODB.Recordset
    End If
End Sub

Public Sub PrintChallan(ByRef pArg1 As Variant)
    Dim rs_3c As ADODB.Recordset
    Dim rs_44 As ADODB.Recordset
    Dim rs_48 As ADODB.Recordset
    Dim rs_54 As ADODB.Recordset
    Dim rs_5c As ADODB.Recordset
    Dim rs_60 As ADODB.Recordset
    Dim rs_88 As ADODB.Recordset
    Dim sSql_68 As String
    Dim sVar_8c As String
    Dim sVar_90 As String
    Dim sVar_94 As String
    Dim sVar_98 As String
    Dim sVar_9c As String
    Dim sVar_a0 As String
    Dim sVar_a4 As String
    Dim sVar_a8 As String
    Dim sVar_ac As String
    sSql_68 = "select * from company"
    Set rs_48 = New ADODB.Recordset
    Call OpenRecordset(rs_48, "select * from company")
    Set rs_54 = New ADODB.Recordset
    Call OpenRecordset(rs_54, "select * from INF WHERE INF.ID_NO='" & pArg1 & "' AND INF.BT='SL'")
    Set rs_60 = New ADODB.Recordset
    Call OpenRecordset(rs_60, " SELECT Item.Name, PTL.Tran_Nos, PTL.Tran_Qty, PTL.Unit_Rate, PTL.Net_Value " & _
        " FROM PTL INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & " WHERE PTL.BT='SL' AND PTL.ID_NO='" & _
        pArg1 & "'")
    Set rs_44 = New ADODB.Recordset
    Call OpenRecordset(rs_44, "SELECT AddOns.AddOns,AddOns.NAME, PTHL.Amount " & _
        " FROM PTHL INNER JOIN AddOns ON PTHL.AddOns = AddOns.AddOns " & _
        " WHERE (AddOns.AddOns=1 Or AddOns.AddOns=2 Or AddOns.AddOns=3  Or AddOns.AddOns=4  Or AddOns.AddOns=5  Or AddOns.AddOns=6  Or AddOns.AddOns=7 )AND PTHL.AddOns=[AddOns].[ADDONS]" & _
        " AND PTHL.BT='SL' and  PTHL.ID_NO='" & pArg1 & "'")
    Set rs_88 = New ADODB.Recordset
    Call OpenRecordset(rs_88, "select * from takadet where id_no='" & pArg1 & "'")
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    Set rs_3c = New ADODB.Recordset
    Call OpenRecordset(rs_3c, "select name,address_1,address_2,address_3,city,sst_no,cst_no,exc_range,exc_division,ecc_no from AccMst a,addr b " & _
        " where a.acc_code=b.acc_code and a.acc_code='" & rs_54!acc_code & "'")
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    Set rs_5c = New ADODB.Recordset
    Call OpenRecordset(rs_5c, "select name from AgentMst " & " where AgentCode=" & rs_54!AgentCode)
    sVar_8c = "| |Shree Ganeshaya Namah| |"
    sVar_8c = "(Issue Under Rule 11 of C.Excise Rules 2002)"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_90 = "Original for Buyer"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_90 = "Duplicate for Transporter"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_90 = "Triplicate for Assessee"
    sVar_8c = "Pre Authentication"
    sVar_8c = "PROFORMA CUM INVOICE"
    sVar_8c = "|------------------------------------------------------------------------------|"
    sVar_8c = "|Range :"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = "Div :"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_9c = "|G.S.T. No.:"
    sVar_8c = "|COLLECTORATE :"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = "|C.S.T. No.:"
    sVar_8c = "|Reg No. :"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_94 = "|Chap. Heading:"
    sVar_8c = "|Name Of Excisable Goods :"
    sVar_90 = "|P.L.A. No.:"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    sVar_8c = "|------------------------------------------------------------------------------|"
    sVar_8c = "|Name & Add Of Buyer    Delv. At"
    sVar_90 = "|Performa No.:"
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_90 = "|Dt Of Remv.:"
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_90 = "|Time Of Remv:"
    sVar_8c = "|Range"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_94 = "Div.:"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_9c = "|Vehicle No.:"
    sVar_8c = "|E.C.C. No."
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_94 = "|G.S.T No.:"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_8c = "|Commissionarate :"
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    sVar_94 = "|Broker/Agent:"
    sVar_8c = "|------------------------------------------------------------------------------|"
    sVar_8c = "|Quality :"
    If rs_60 = 0 Then
        Set rs_60 = New ADODB.Recordset
    End If
    sVar_8c = "|------------------------------------------------------------------------------|"
    sVar_8c = "Sr.No"
    sVar_90 = "Mtrs"
    sVar_94 = "Weight"
    sVar_98 = "Sr.No"
    sVar_9c = "Mtrs"
    sVar_a0 = "Weight"
    sVar_a4 = "Sr.No"
    sVar_a8 = "Mtrs"
    sVar_ac = "Weight"
    sVar_8c = "|------------------------------------------------------------------------------|"
    If rs_88 = 0 Then
        Set rs_88 = New ADODB.Recordset
    End If
    rs_88.MoveFirst
    Do
        If rs_88 = 0 Then
            Set rs_88 = New ADODB.Recordset
        End If
        If Not rs_88.EOF Then
            If rs_88 = 0 Then
                Set rs_88 = New ADODB.Recordset
            End If
            If rs_88 = 0 Then
                Set rs_88 = New ADODB.Recordset
            End If
            If rs_88 = 0 Then
                Set rs_88 = New ADODB.Recordset
            End If
            rs_88.MoveNext
        End If
    Loop
    sVar_8c = "|------------------------------------------------------------------------------|"
    If rs_88 = 0 Then
        Set rs_88 = New ADODB.Recordset
    End If
    sVar_8c = "--------------------------------------------------------------------------------"
    sVar_8c = "Terms & Condition:"
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    If rs_48 = 0 Then
        Set rs_48 = New ADODB.Recordset
    End If
    If rs_54 = 0 Then
        Set rs_54 = New ADODB.Recordset
    End If
    If rs_60 = 0 Then
        Set rs_60 = New ADODB.Recordset
    End If
    If rs_44 = 0 Then
        Set rs_44 = New ADODB.Recordset
    End If
    If rs_3c = 0 Then
        Set rs_3c = New ADODB.Recordset
    End If
    If rs_5c = 0 Then
        Set rs_5c = New ADODB.Recordset
    End If
End Sub

Public Sub ResetForm()
    Dim sSql_18 As String
    sSql_18 = "select * from inf where bt='SL'"
    If mRs = 0 Then
        Set mRs = New ADODB.Recordset
    End If
    Call OpenRecordset(mRs, "select * from inf where bt='SL'")
    If mRs = 0 Then
        Set mRs = New ADODB.Recordset
    End If
    ctl_304.ReportFileName = "id_no"
End Sub
