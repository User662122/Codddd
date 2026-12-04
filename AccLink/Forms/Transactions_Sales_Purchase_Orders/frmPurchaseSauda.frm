VERSION 5.00
Begin VB.Form frmPurchaseSauda
   Caption         =   "frmPurchaseSauda"
End
Attribute VB_Name = "frmPurchaseSauda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPurchaseSauda (Forms/Transactions_Sales_Purchase_Orders/frmPurchaseSauda.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_44 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_88 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset

Private Sub QueryData_16837a0()
    Dim rs_3c As ADODB.Recordset
    If mField_5c = "Purchase" Then
        If mRsAux <> 0 Then
            mField_68 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) " & _
                "       INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) " & _
                "     INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & mRs & _
                "' " & "  And Sauda.Fin ='N' "
            If "" <> Trim(mField_44) Then
                mField_68 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                    "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) " & _
                    "       INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) " & _
                    "     INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & _
                    mRs & "' " & "  And Sauda.Fin ='N' " & "  and not (" & mField_44 & ") "
            End If
            mField_68 = "SELECT Sauda.SaudaDocNo, Sauda.SaudaNo, Sauda.SaudaDocDate, Item.Name, AgentMst.Name, AccMst.Name, Sauda.Rate, Sauda.NoOfLot, Sauda.PurLot " & _
                "FROM ((AgentMst INNER JOIN Sauda ON AgentMst.AgentCode = Sauda.AgentCode) " & _
                "       INNER JOIN AccMst ON Sauda.SuppCode = AccMst.Acc_code) " & _
                "     INNER JOIN Item ON Sauda.ItemCode = Item.ItemCode " & "WHERE Sauda.SuppCode = '" & mRs & _
                "' " & "  And Sauda.Fin ='N' " & "  and not (" & mField_44 & ") " & _
                "order by format(sauda.saudadocdate,'yyyymmdd'),sauda.saudano"
        Else
            mField_68 = "SELECT sauda.SaudaDocNo, sauda.SaudaNo, sauda.SaudaDocDate, item.Name, agentMst.Name, accmst.Name as ACNAME, sauda.Rate, sauda.NoOfLot, sauda.PurLot " & _
                "from sauda , item , agentMst , accmst " & "where sauda.Fin ='N' " & _
                "  and sauda.agentcode = agentMst.agentcode " & "  and sauda.itemcode = item.itemcode " & _
                "  and sauda.Suppcode = accmst.acc_code " & "  and accmst.acc_type in ('02','52') " & _
                "  and accmst.grp_code = '" & mRsAux & "' "
            If "" <> Trim(mField_44) Then
                mField_68 = "SELECT sauda.SaudaDocNo, sauda.SaudaNo, sauda.SaudaDocDate, item.Name, agentMst.Name, accmst.Name as ACNAME, sauda.Rate, sauda.NoOfLot, sauda.PurLot " & _
                    "from sauda , item , agentMst , accmst " & "where sauda.Fin ='N' " & _
                    "  and sauda.agentcode = agentMst.agentcode " & "  and sauda.itemcode = item.itemcode " & _
                    "  and sauda.Suppcode = accmst.acc_code " & "  and accmst.acc_type in ('02','52') " & _
                    "  and accmst.grp_code = '" & mRsAux & "' " & "  and not (" & mField_44 & ") "
            End If
            mField_68 = "SELECT sauda.SaudaDocNo, sauda.SaudaNo, sauda.SaudaDocDate, item.Name, agentMst.Name, accmst.Name as ACNAME, sauda.Rate, sauda.NoOfLot, sauda.PurLot " & _
                "from sauda , item , agentMst , accmst " & "where sauda.Fin ='N' " & _
                "  and sauda.agentcode = agentMst.agentcode " & "  and sauda.itemcode = item.itemcode " & _
                "  and sauda.Suppcode = accmst.acc_code " & "  and accmst.acc_type in ('02','52') " & _
                "  and accmst.grp_code = '" & mRsAux & "' " & "  and not (" & mField_44 & ") " & _
                "order by format(saudadocdate,'yyyymmdd'),sauda.saudano"
            mField_68 = "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish " & _
                "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & _
                "WHERE (((ReceiptMst.RecFin)='N'))"
        End If
    End If
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "SELECT ReceiptMst.ReceiptDocNo, ReceiptMst.ReceiptDocDate, ReceiptMst.LotNo, Item.Name, ReceiptMst.Pcs, ReceiptMst.Mtr, ReceiptMst.GreyMtr, ReceiptMst.Amt, ReceiptMst.Finish " & _
        "FROM ReceiptMst INNER JOIN Item ON ReceiptMst.ItemCode = Item.ItemCode " & _
        "WHERE (((ReceiptMst.RecFin)='N'))", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub Proc_01684e40()
    Dim vVar_24 As Variant
    On Error Resume Next
    Me = vVar_24
End Sub

Private Sub Proc_01685210()
    If mField_60.RecordCount <= 0 Then
        MsgBox "No Sauda Pending", 64, "Message"
        mRsCheck = ""
    End If
End Sub

Private Sub Proc_016853e0()
    If Me = 13 Then
        If Me < 0 Then
            If Me = 27 Then
                mRsCheck = ""
            End If
        End If
    End If
End Sub
