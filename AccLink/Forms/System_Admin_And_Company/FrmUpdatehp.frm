VERSION 5.00
Begin VB.Form FrmUpdatehp
   Caption         =   "FrmUpdatehp"
End
Attribute VB_Name = "FrmUpdatehp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmUpdatehp (Forms/System_Admin_And_Company/FrmUpdatehp.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 1)
' =============================================================================

Private mField_100 As Variant
Private mField_54 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mSql As String

Private Sub QueryData_e07000()
    Dim rs_18 As ADODB.Recordset
    Dim rs_2c As ADODB.Recordset
    Dim rs_30 As ADODB.Recordset
    Dim vVar_68 As Variant
    Dim vVar_b8 As Variant
    Set rs_2c = New ADODB.Recordset
    Call OpenRecordset(rs_2c, "select * from INF " & " where BT='SL' ")
    Do
        If rs_2c = 0 Then
            Set rs_2c = New ADODB.Recordset
        End If
        If rs_2c = 0 Then
            Set rs_2c = New ADODB.Recordset
        End If
        Set rs_2c = New ADODB.Recordset
        Call OpenRecordset(rs_30, "select * from takadet " & " where BT='SL' AND id_no = '" & vVar_68 & _
            "' And " & " Tran_type = '" & vVar_b8 & "' ")
    Loop
    Set rs_2c = New ADODB.Recordset
    Set rs_18 = New ADODB.Recordset
    Call OpenRecordset(rs_18, "select *  from ItemTrn " & "where bt = 'SL' " & "  and doc_no = '" & "' " & _
        "  and tran_type = '" & vVar_b8 & "' ")
    Set rs_18 = New ADODB.Recordset
    If rs_18 = 0 Then
        Set rs_18 = New ADODB.Recordset
    End If
    If rs_2c = 0 Then
        Set rs_2c = New ADODB.Recordset
    End If
End Sub
