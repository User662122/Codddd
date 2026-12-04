VERSION 5.00
Begin VB.Form frmRepDesignWiseColoePend
   Caption         =   "frmRepDesignWiseColoePend"
   Begin MSFlexGridLib.MSFlexGrid msf_30c
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmRepDesignWiseColoePend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRepDesignWiseColoePend (Forms/Reports_Registers_Stock_Tax/frmRepDesignWiseColoePend.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 4)
' =============================================================================

Private mField_138 As Variant
Private mField_150 As Variant
Private mField_154 As Variant
Private mField_158 As Variant
Private mField_1ec As Variant
Private mField_54 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_d8 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_bafb60()
    Dim vVar_104 As Variant
    Dim vVar_44 As Variant
    mRsAux = "{DesignMst.DesignNo} "
    mRsCheck = 65535
    If "{DesignMst.DesignNo} " & 0x52999c & " or " & "{DesignMst.DesignNo} " & 0x52999c & "{DesignMst.DesignNo} " & 0x52999c = "" Then
        MsgBox "No Design No. Selected", 64, "Message"
    Else
        CrystalReport1.DataFiles(0) = gDataPath
        CrystalReport1.ReportFileName = App
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = App & gDbPassword
        CrystalReport1.Value = gCompName
        CrystalReport1.Value = gCompAdr1
        CrystalReport1.Value = gCompAdr3
        CrystalReport1.SelectionFormula = gCompAdr3
        CrystalReport1.WindowState = 2
        CrystalReport1.Value = vVar_104
        CrystalReport1.Value = vVar_44
        CrystalReport1.Value = vVar_104
        CrystalReport1.Destination = 0
        CrystalReport1.Action = 1
    End If
End Sub

Private Sub QueryData_bb0c70()
    Dim rs_1c As ADODB.Recordset
    Set rs_1c = New ADODB.Recordset
    rs_1c.Open "Select * from DesignMst Order by DesignDocNo", gCon, adOpenKeyset, adLockOptimistic
    If rs_1c.EOF Then
        rs_1c.MoveFirst
        Do
            If Not rs_1c.EOF Then
                rs_1c.MoveNext
            End If
        Loop
    End If
End Sub
