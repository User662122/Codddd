VERSION 5.00
Begin VB.Form frmDesignTaka
   Caption         =   "frmDesignTaka"
   Begin VB.Label lbl_300
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.TextBox txt_314
   End
   Begin VB.TextBox txt_318
   End
   Begin VB.TextBox txt_31c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.ComboBox cbo_328
   End
End
Attribute VB_Name = "frmDesignTaka"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmDesignTaka (Forms/Masters/frmDesignTaka.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 8)
' =============================================================================

Private mField_1a4 As Variant
Private mField_204 As Variant
Private mField_3a As Variant
Private mField_54 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mSql As String

Private Sub Proc_00b4c4f0()
    Dim vVar_44 As Variant
    If cbo_308 <> 0 Then
        cbo_308.AddItem Me
    Else
        If CrystalReport1.Value <> "" Then
        Else
            MsgBox "Meters can not exceed " & CStr(gVar_18931e8) & " meters.", 64, "Error..."
            cbo_308.AddItem 0
            txt_31c.Text = CStr(Val(txt_31c.Text))
            txt_318.Text = CStr(Val(txt_318.Text))
            txt_314.Text = CStr(gVar_18931e8)
            If mRsAux = 0 Then
                If cbo_328 & vVar_44 <> 2 Then
                Else
                    cbo_328.WindowTitle = cbo_328 & vVar_44
                End If
            End If
            cbo_328.Value = 0x18931e4
            cbo_328.Value = CStr(cbo_328 & vVar_44)
            cbo_328.Value = CrystalReport1 & vVar_44
            cbo_328.Value = CStr(Val(cbo_308.Text))
            cbo_328.Value = CrystalReport1 & vVar_44
            cbo_308.Text = ""
            cbo_308.AddItem cbo_328
        End If
    End If
End Sub

Private Sub Proc_00b4d3a0()
    ctl_338.Text = txt_31c.Text
End Sub

Private Sub Proc_00b4d5a0()
    Dim vVar_54 As Variant
    If cbo_328.Value = "" Then
        cbo_308.Text = cbo_328.Value
        CrystalReport1.Value = vVar_54
        txt_31c.Text = CStr(Val(txt_31c.Text))
        txt_318.Text = CStr(Val(txt_318.Text))
        txt_314.Text = CStr(gVar_18931e8)
        mRsAux = 65535
        cbo_308.AddItem lbl_300
    End If
End Sub

Private Sub Proc_00b4dd20(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim vVar_2c As Variant
    If pArg2 = 2 Then
        If pArg1 = 46 Then
            If cbo_328.WindowTitle <> 2 Then
                cbo_328.Value = ""
                txt_31c.Text = CStr(0)
                txt_318.Text = CStr(0)
                txt_314.Text = CStr(gVar_18931e8)
            Else
                txt_31c.Text = CStr(Val(vVar_2c.Text))
                txt_318.Text = CStr(IIf(0, -1, 0))
                txt_314.Text = CStr(gVar_18931e8)
                mField_3a = 10
                Do
                    cbo_328.Value = 8
                Loop
            End If
        End If
    End If
End Sub

Private Sub PrintReport_b4efb0()
    Dim rs_1c As ADODB.Recordset
    Dim sSql_18 As String
    Dim vVar_30 As Variant
    Set rs_1c = New ADODB.Recordset
    sSql_18 = "Select * from ColorMst"
    Call OpenRecordset(rs_1c, "Select * from ColorMst")
    If rs_1c.EOF Then
        rs_1c.MoveFirst
    End If
    CrystalReport1.Value = vVar_30
    CrystalReport1.ReportFileName = "ColorNo"
    cbo_328.Value = 800
    cbo_328.Value = 2000
    cbo_328.Value = 900
    cbo_328.Value = 0
    cbo_328.WindowTitle = 2
    txt_31c.Text = ""
    txt_318.Text = ""
End Sub
