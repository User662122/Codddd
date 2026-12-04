VERSION 5.00
Begin VB.Form frmSaleDet
   Caption         =   "frmSaleDet"
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_304
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.Label lbl_310
   End
   Begin VB.ComboBox cbo_330
   End
   Begin VB.ComboBox cbo_414
   End
   Begin VB.ComboBox cbo_470
   End
End
Attribute VB_Name = "frmSaleDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmSaleDet (Forms/Transactions_Sales_Purchase_Orders/frmSaleDet.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_204 As Variant
Private mField_54 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mRs As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b78000()
    cbo_330.Value = cbo_308.Text
    cbo_330.Value = cbo_304.Text
    cbo_330.Value = cbo_300.Text
    cbo_30c.Text = ""
    cbo_308.Text = ""
    cbo_304.Text = ""
    cbo_300.Text = ""
End Sub

Private Sub Proc_00b785f0()
    cbo_470.Text = CStr(Val(cbo_330.Value))
End Sub

Private Sub Proc_00b788b0()
    cbo_30c.Text = cbo_330.Value
    cbo_304.Text = cbo_330.Value
    cbo_300.Text = CStr(Val(cbo_30c.Text))
    cbo_308.AddItem cbo_330
End Sub

Private Sub PrintReport_b79050()
    Dim rs_3c As ADODB.Recordset
    Set rs_3c = New ADODB.Recordset
    rs_3c.Open "Select * from ColorMst", gCon, adOpenKeyset, adLockOptimistic
    ctl_32c.ReportFileName = "ColorNo"
    rs_3c.Open "SELECT DesignTaka.DesignDocNo, DesignTaka.Type, DesignTaka.SrNo, DesignTaka.ColorNo, ColorMst.Color_Desc, DesignTaka.RecMeter, DesignTaka.SaleMeter, DesignDet.DesignNo " & _
        "FROM ((DesignMst INNER JOIN DesignDet ON DesignMst.DesignDocNo = DesignDet.DesignDocNo) INNER JOIN DesignTaka ON DesignDet.DesignDocNo = DesignTaka.DesignDocNo) INNER JOIN ColorMst ON DesignTaka.ColorNo = ColorMst.ColorNo " & _
        "WHERE DesignDet.DesignNo = " & CStr(Val(CStr(0))) & " " & _
        "ORDER BY DesignTaka.DesignDocNo,DesignTaka.SrNo", gCon, adOpenKeyset, adLockOptimistic
    If rs_3c.EOF Then
        rs_3c.MoveFirst
    End If
    cbo_330.Value = 0
    cbo_330.Value = 500
    cbo_330.Value = 0
    cbo_330.Value = 2235
    cbo_330.Value = 825
    cbo_330.Value = 570
    cbo_330.Value = 825
    Do
        If Not rs_3c.EOF Then
            cbo_330.WindowTitle = 2
            cbo_330.Value = rs_3c!designdocno
            cbo_330.Value = rs_3c!Type
            cbo_330.Value = rs_3c!SRNO
            cbo_330.Value = rs_3c!ColorNo
            cbo_330.Value = rs_3c!Color_desc
            cbo_330.Value = rs_3c!RecMeter
            cbo_330.Value = rs_3c!SaleMeter
            cbo_330.Value = CStr(Val(cbo_330.Value))
            cbo_330.Value = rs_3c!designNo
            rs_3c.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_00b7a950()
    cbo_304.Text = CStr(Val(cbo_414.Text))
    cbo_300.Text = CStr(Val(cbo_30c.Text))
End Sub
