VERSION 5.00
Begin VB.Form frmUpdation
   Caption         =   "frmUpdation"
   Begin VB.Label lbl_308
   End
End
Attribute VB_Name = "frmUpdation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmUpdation (Forms/System_Admin_And_Company/frmUpdation.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1a4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_78 As Variant
Private mField_80 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_896820()
    Dim rs_68 As ADODB.Recordset
    Dim vVar_11c As Variant
    Dim vVar_15c As Variant
    Dim vVar_38 As Variant
    Dim vVar_bc As Variant
    mSql = "update accmst " & "set cr_amt = 0,db_amt = 0,cl_bal = 0,cl_dbcr='D'"
    mSql = "update accmst " & "set op_bal = 0,grp_flag = 'Y' " & _
        "where acc_code in (select parent_code from accbom) "
    mSql = "update accmst " & "set grp_flag = 'N' " & "where acc_code not in (select parent_code from accbom) "
    mSql = "select * from eff order by acc_code"
    Call OpenRecordset(mRsAux, "select * from eff order by acc_code")
    mSql = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_68 = New ADODB.Recordset
    mSql = "Select * from accmst " & "order by acc_code"
    Set rs_68 = New ADODB.Recordset
    Do
        Do
            If "Y" <> vVar_bc Then
                Do
                    If vVar_38 <> "C" Then
                        Call Proc_00707580()
                    Else
                        Call Proc_00707580()
                    End If
                    Call Proc_00707660()
                Loop
            End If
        Loop
    Loop
    Do
        Do
            Call Proc_00707580()
            Call Proc_00707660()
        Loop
    Loop
    Call Proc_00707580()
    Call Proc_00707660()
    mSql = "delete from billhist"
    mSql = "select * from opbill"
    Call OpenRecordset(mField_44, "select * from opbill")
    mSql = "select * from billhist"
    Call OpenRecordset(mField_48, "select * from billhist")
    mSql = "select * from inf " & "where bt IN  ('PU','SL','DN','CN') " & "order by bt,id_no"
    Call OpenRecordset(mRsTemp, "select * from inf " & "where bt IN  ('PU','SL','DN','CN') " & "order by bt,id_no")
    mSql = "select a.*,c.refno,c.refdate " & "from eff a, accmst b, inf c " & "where a.bt = 'JV' " & _
        "  and a.acc_code = b.acc_code " & "  and (b.acc_type = '01' or b.acc_type = '51') " & _
        "  and a.Dbcr = 'D' " & "  and a.bt = c.bt " & "  and a.vchno = c.vchno " & _
        "  and a.tran_type = c.tran_type"
    Call OpenRecordset(mRsAux, "select a.*,c.refno,c.refdate " & "from eff a, accmst b, inf c " & _
        "where a.bt = 'JV' " & "  and a.acc_code = b.acc_code " & _
        "  and (b.acc_type = '01' or b.acc_type = '51') " & "  and a.Dbcr = 'D' " & "  and a.bt = c.bt " & _
        "  and a.vchno = c.vchno " & "  and a.tran_type = c.tran_type")
    mSql = "select a.*,c.refno,c.refdate " & "from eff a, accmst b, inf c " & "where a.bt = 'JV' " & _
        "  and a.acc_code = b.acc_code " & "  and (b.acc_type = '02' or b.acc_type = '52') " & _
        "  and a.Dbcr = 'C' " & "  and a.bt = c.bt " & "  and a.vchno = c.vchno " & _
        "  and a.tran_type = c.tran_type"
    Call OpenRecordset(mRsAux, "select a.*,c.refno,c.refdate " & "from eff a, accmst b, inf c " & _
        "where a.bt = 'JV' " & "  and a.acc_code = b.acc_code " & _
        "  and (b.acc_type = '02' or b.acc_type = '52') " & "  and a.Dbcr = 'C' " & "  and a.bt = c.bt " & _
        "  and a.vchno = c.vchno " & "  and a.tran_type = c.tran_type")
    mSql = "update inf set adj_amt = 0"
    mSql = "update billhist set adj_amt = 0"
    mSql = "update oppayhist set adj_amt = 0"
    mSql = "select * from payhist"
    Set rs_68 = New ADODB.Recordset
    Do
        mSql = "update  oppayhist set adj_amt = adj_amt + " & " " & "where bt = '" & _
            (0 <> "" And "Y" <> vVar_bc) & "' " & "  and tran_type = '" & vVar_11c & "' " & _
            "  and vchno = '" & vVar_15c & "' "
        mSql = "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & _
            "' " & "  and tran_type = '" & vVar_11c & "' " & "  and vchno = '" & vVar_15c & "' "
        mSql = "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & _
            " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & _
            (0 <> "" And "Y" <> vVar_bc) & "' " & "' " & "  and tran_type = '" & _
            "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & _
            "' " & "  and tran_type = '" & vVar_11c & "' " & "' " & "  and vchno = '" & _
            "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & (0 <> "" And "Y" <> vVar_bc) & _
            "' " & "  and tran_type = '" & vVar_11c & "' " & "  and vchno = '" & vVar_15c & "' " & "' "
    Loop
End Sub

Private Sub Proc_008a0110()
    Call Proc_00703b80()
End Sub
