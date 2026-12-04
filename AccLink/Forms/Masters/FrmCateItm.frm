VERSION 5.00
Begin VB.Form FrmCateItm
   Caption         =   "FrmCateItm"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_310
   End
End
Attribute VB_Name = "FrmCateItm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmCateItm (Forms/Masters/FrmCateItm.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 3)
' =============================================================================

Private mField_54 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_13fe7b0()
    Dim vVar_74 As Variant
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\CatItem.rpt"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & "\Reports\CatItem.rpt" & gDbPassword
    CrystalReport1.Value = vVar_74
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    If CrystalReport_310.Value <> 0x566d30 Then
        CrystalReport1.SelectionFormula = "{CatMast.Cat_Desc} = '" & CrystalReport_310.Value & "'"
    End If
    CrystalReport1.Action = 1
End Sub

Private Sub Proc_013ff170()
    Dim rs_18 As ADODB.Recordset
    Dim vVar_64 As Variant
    Dim vVar_a8 As Variant
    Call Proc_00703b80()
    mRs = " select  Cat_Desc from catmast order by Cat_Desc "
    Set rs_18 = New ADODB.Recordset
    Do
        If mRsAux <= vVar_a8 Then
            mRsAux = rs_18
        End If
    Loop
    CrystalReport_310.Value = vVar_64
    MsgBox "Categories not found..!", 64
End Sub
