VERSION 5.00
Begin VB.Form frmRptProdReg
   Caption         =   "frmRptProdReg"
   Begin VB.Label lbl_300
   End
End
Attribute VB_Name = "frmRptProdReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRptProdReg (Forms/Reports_Registers_Stock_Tax/frmRptProdReg.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 8)
' =============================================================================

Private mField_1a4 As Variant
Private mField_54 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mSql As String

Private Sub Proc_00ca9240()
    Dim sVar_18 As String
    MsgBox "Do you want to print Purchase Register?", 4
    If MsgBox "Do you want to print Purchase Register?", 4 <> 6 Then
        sVar_18 = 0x530704
    End If
End Sub

Private Sub QueryData_ca93f0()
    Dim rs_20 As ADODB.Recordset
    Dim rs_24 As ADODB.Recordset
    Dim rs_2c As ADODB.Recordset
    Dim rs_38 As ADODB.Recordset
    Dim rs_3c As ADODB.Recordset
    Dim rs_54 As ADODB.Recordset
    Dim rs_60 As ADODB.Recordset
    ctl_314.WindowTitle = 0
    ctl_314.WindowTitle = ctl_314.WindowTitle
    ctl_314.Value = 1000
    ctl_314.Value = " Date"
    ctl_314.Value = " Op. St."
    ctl_314.Value = "Prod Mtr"
    ctl_314.Value = "Tot[2+3]"
    ctl_314.Value = "Sal Mtr"
    ctl_314.Value = "Clos St."
    ctl_314.Value = "Inv Dt."
    ctl_314.Value = "Inv No."
    ctl_314.Value = "Value"
    ctl_314.Value = "Duty 8%"
    ctl_314.Value = "Duty 2%"
    ctl_314.Value = "Remarks"
    Set rs_54 = New ADODB.Recordset
    Call OpenRecordset(rs_54, "select sum(QtyMtrOpStock) as sumOfOpSt " & " FROM item,CatMast" & _
        " WHERE item.CatNo=CatMast.CatNo" & " and catmast.cat_type = 1")
    Set rs_54 = New ADODB.Recordset
    If IsNull(rs_54!sumofOpst) Then
    Else
        Set rs_54 = New ADODB.Recordset
    End If
    Set rs_38 = New ADODB.Recordset
    Call OpenRecordset(rs_38, "SELECT sum(TRAN_QTY) AS sumOfOpSt" & " From itemTRN " & _
        " WHERE (BT<>'PU' AND BT<>'RE' AND BT<>'RI' AND BT<>'CP' AND BT<>'JR' AND BT<>'PR')" & _
        " and doc_date>#" & Format(gSeries, "MM/dd/yyyy") & "#,'" & " and doc_date<#" & _
        Format(ctl_310.Value, "MM/dd/yyyy") & "#,'")
    Set rs_38 = New ADODB.Recordset
    If IsNull(rs_38!sumofOpst) Then
    Else
        Set rs_38 = New ADODB.Recordset
    End If
    Do
        ctl_314.WindowTitle = ctl_314.WindowTitle
        ctl_314.Value = CStr(Format(ctl_310.Value, "dd/MM/yyyy"))
        ctl_314.Value = ctl_314.WindowTitle
        ctl_314.Value = CStr(0)
        ctl_314.Value = ctl_314.WindowTitle
        Set rs_3c = New ADODB.Recordset
        Call OpenRecordset(rs_3c, "select doc_date,sum(tran_qty) as SumOfProdQty from itemtrn " & _
            " where (BT='JR' OR BT='PR') " & " AND (doc_Date=#" & _
            Format(Format(ctl_310.Value, "dd/MM/yyyy"), "MM/dd/yyyy") & "#" & " Group By doc_date")
        Set rs_3c = New ADODB.Recordset
        If Not rs_3c.BOF Then
            ctl_314.Value = CStr(0)
        Else
            Set rs_3c = New ADODB.Recordset
            ctl_314.Value = CStr(0)
            Set rs_3c = New ADODB.Recordset
            ctl_314.Value = ctl_314.WindowTitle
        End If
        ctl_314.Value = CStr(Val(ctl_314.Value))
        Set rs_24 = New ADODB.Recordset
        Call OpenRecordset(rs_24, "select * from INF " & " where BT='SL' " & " AND (vchDate=#" & _
            Format(Format(ctl_310.Value, "dd/MM/yyyy"), "MM/dd/yyyy") & "#")
        Do
            Set rs_24 = New ADODB.Recordset
            ctl_314.WindowTitle = ctl_314.WindowTitle
            ctl_314.Value = CStr(Format(ctl_310.Value, "dd/MM/yyyy"))
            ctl_314.Value = CStr(Val(ctl_314.Value))
            Set rs_24 = New ADODB.Recordset
            Set rs_2c = New ADODB.Recordset
            Call OpenRecordset(rs_2c, "SELECT PTL.Net_Value,PTL.Tran_Qty " & " FROM PTL  " & _
                " WHERE PTL.BT='SL' AND PTL.ID_NO='" & rs_24!id_no & "'")
            Set rs_2c = New ADODB.Recordset
            If Not rs_2c.EOF Then
                ctl_314.Value = CStr(0)
                ctl_314.Value = CStr(Val(ctl_314.Value))
                ctl_314.Value = CStr(0)
                ctl_314.Value = CStr(Val(ctl_314.Value))
                Set rs_24 = New ADODB.Recordset
                ctl_314.Value = rs_24!vchdate
                Set rs_24 = New ADODB.Recordset
                ctl_314.Value = rs_24!vchno
                ctl_314.Value = CStr(0)
            Else
                ctl_314.Value = CStr(0)
                ctl_314.Value = CStr(Val(ctl_314.Value))
                Set rs_2c = New ADODB.Recordset
                ctl_314.Value = rs_2c!Tran_Qty
                ctl_314.Value = CStr(Val(ctl_314.Value))
                Set rs_24 = New ADODB.Recordset
                ctl_314.Value = rs_24!vchdate
                Set rs_24 = New ADODB.Recordset
                ctl_314.Value = rs_24!vchno
                Set rs_2c = New ADODB.Recordset
                ctl_314.Value = rs_24!vchno
            End If
            Set rs_24 = New ADODB.Recordset
            Set rs_20 = New ADODB.Recordset
            Call OpenRecordset(rs_20, "SELECT PTHL.Amount as bedamt" & " FROM PTHL  " & _
                " WHERE PTHL.AddOns=1 AND PTHL.BT='SL' and  PTHL.ID_NO='" & rs_24!id_no & "'")
            Set rs_20 = New ADODB.Recordset
            If Not rs_20.BOF Then
                ctl_314.Value = CStr(0)
            Else
                Set rs_20 = New ADODB.Recordset
                ctl_314.Value = CStr(0)
                Set rs_20 = New ADODB.Recordset
            End If
            Set rs_24 = New ADODB.Recordset
            Set rs_60 = New ADODB.Recordset
            Call OpenRecordset(rs_60, "SELECT PTHL.Amount as sedamt" & " FROM PTHL  " & _
                " WHERE PTHL.AddOns=3 AND PTHL.BT='SL' and  PTHL.ID_NO='" & rs_24!id_no & "'")
            Set rs_60 = New ADODB.Recordset
            If Not rs_60.BOF Then
                ctl_314.Value = CStr(0)
            Else
                Set rs_60 = New ADODB.Recordset
                ctl_314.Value = CStr(0)
                Set rs_60 = New ADODB.Recordset
            End If
            ctl_314.Value = ""
            Set rs_24 = New ADODB.Recordset
            rs_24.MoveNext
            Set rs_20 = New ADODB.Recordset
            rs_20.Close
            Set rs_60 = New ADODB.Recordset
            rs_60.Close
        Loop
    Loop
    ctl_314.WindowTitle = ctl_314.Value
    ctl_314.Value = "___________"
    ctl_314.WindowTitle = ctl_314.WindowTitle
    ctl_314.Value = ctl_314.WindowTitle
End Sub

Public Sub PrintToFile()
    Dim vVar_50 As Variant
    Call GetPrintSetup()
    Do
        mRs = vVar_50 & vVar_50 & vVar_50 & vVar_50
        mRsAux = ctl_718
    Loop
End Sub

Public Sub alignStr(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
End Sub
