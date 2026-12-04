VERSION 5.00
Begin VB.Form frmMstTrn
   Caption         =   "frmMstTrn"
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_310
   End
   Begin VB.TextBox txt_328
   End
End
Attribute VB_Name = "frmMstTrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMstTrn (Forms/Masters/frmMstTrn.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1c8 As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_115df00()
    ctl_334.ReportFileName = "Database File | *.mdb"
    cbo_310.Text = ctl_334.Value
End Sub

Private Sub QueryData_115e230()
    Dim cn_4c As ADODB.Connection
    MsgBox "No Such File : ", 16, "Error"
    If "ACCURATE.MDB" <> UCase(Right(cbo_30c, 12)) Then
        MsgBox "Please Select Only Accurate.Mdb", 16, "Error"
    Else
        MsgBox "No Such File : ", 16, "Error"
        If "ACCURATE.MDB" <> UCase(Right(cbo_310, 12)) Then
            MsgBox "Please Select Only Accurate.Mdb", 16, "Error"
        End If
    End If
    Set cn_4c = New ADODB.Connection
    mField_6c = "select * from control"
    Call OpenRecordsetCon(mField_44, "select * from control", mRsAux)
    mField_6c = "select a.*,ucase(a.name) as UNAME from agentmst a order by agentcode"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(a.name) as UNAME from agentmst a order by agentcode", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(a.name) as UNAME from agentmst a order by agentcode", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from AccGrp a order by grp_code"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(name) AS UNAME from AccGrp a order by grp_code", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(name) AS UNAME from AccGrp a order by grp_code", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from agentmst a order by agentcode"
    Call OpenRecordsetCon(mField_48, "select a.*,ucase(name) AS UNAME from agentmst a order by agentcode", mRs)
    Call OpenRecordsetCon(mField_4c, "select a.*,ucase(name) AS UNAME from agentmst a order by agentcode", mRsAux)
    mField_6c = "select a.*,ucase(Millname) AS UNAME  from MillMst a order by MillCode"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(Millname) AS UNAME  from MillMst a order by MillCode", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(Millname) AS UNAME  from MillMst a order by MillCode", mRsAux)
    mField_6c = "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from Transport a order by Transportcode"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(name) AS UNAME from Transport a order by Transportcode", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(name) AS UNAME from Transport a order by Transportcode", mRsAux)
    mField_6c = "select a.*,ucase(taxcode) AS UNAME from TaxCode a order by taxcode"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(taxcode) AS UNAME from TaxCode a order by taxcode", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(taxcode) AS UNAME from TaxCode a order by taxcode", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from Addons1 a order by addons"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(name) AS UNAME from Addons1 a order by addons", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(name) AS UNAME from Addons1 a order by addons", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from accmst a order by acc_code"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", mRsAux)
    Call OpenRecordsetCon(mField_48, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", mRs)
    Call OpenRecordsetCon(mField_4c, "select a.*,ucase(name) AS UNAME from accmst a order by acc_code", mRsAux)
    mField_6c = "select * from accbom order by compon_code"
    Call OpenRecordsetCon(mField_58, "select * from accbom order by compon_code", mRs)
    Call OpenRecordsetCon(mField_5c, "select * from accbom order by compon_code", mRsAux)
    Do
        MsgBox "Please Assign Parent MANUALY To ", 0
    Loop
    mField_6c = "select * from addr order by Acc_Code"
    Call OpenRecordsetCon(mRsCheck, "select * from addr order by Acc_Code", mRs)
    Call OpenRecordsetCon(mRsTemp, "select * from addr order by Acc_Code", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code"
    Call OpenRecordsetCon(mField_48, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRs)
    Call OpenRecordsetCon(mField_4c, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRsAux)
    mField_6c = "select * from addr_ship order by Acc_Code"
    Call OpenRecordsetCon(mRsCheck, "select * from addr_ship order by Acc_Code", mRs)
    Call OpenRecordsetCon(mRsTemp, "select * from addr_ship order by Acc_Code", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code"
    Call OpenRecordsetCon(mField_48, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRs)
    Call OpenRecordsetCon(mField_4c, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from AddOns a order by AddOns"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(name) AS UNAME from AddOns a order by AddOns", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(name) AS UNAME from AddOns a order by AddOns", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code"
    Call OpenRecordsetCon(mField_48, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRs)
    Call OpenRecordsetCon(mField_4c, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRsAux)
    mField_6c = "select a.*,ucase(unit) AS UUNIT from UnitMst a order by Unit"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(unit) AS UUNIT from UnitMst a order by Unit", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(unit) AS UUNIT from UnitMst a order by Unit", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from item a order by itemcode"
    Call OpenRecordsetCon(mRsCheck, "select a.*,ucase(name) AS UNAME from item a order by itemcode", mRs)
    Call OpenRecordsetCon(mRsTemp, "select a.*,ucase(name) AS UNAME from item a order by itemcode", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code"
    Call OpenRecordsetCon(mField_48, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRs)
    Call OpenRecordsetCon(mField_4c, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRsAux)
    mField_6c = "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo"
    Call OpenRecordsetCon(mSql, "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo", mRs)
    Call OpenRecordsetCon(mField_54, "select a.*,ucase(cat_desc) AS UNAME from CatMast a order by CatNo", mRsAux)
    mField_6c = "select * from accbom order by compon_code"
    Call OpenRecordsetCon(mRsCheck, "select * from accbom order by compon_code", mRs)
    Call OpenRecordsetCon(mRsTemp, "select * from accbom order by compon_code", mRsAux)
    mField_6c = "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code"
    Call OpenRecordsetCon(mField_48, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRs)
    Call OpenRecordsetCon(mField_4c, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRsAux)
    Call OpenRecordsetCon(mField_54, "select a.*,ucase(name) AS UNAME from AccMst a order by Acc_code", mRsAux)
    mField_8 = "IT-AC-IN"
    mField_10 = "LINE-ADDON"
    mField_18 = "RECTRNTYPE"
    mField_20 = "EXCPLA"
    mField_28 = "JOB-CHG"
    mField_6c = "select * from control order by prog_name"
    Call OpenRecordsetCon(mRsCheck, "select * from control order by prog_name", mRs)
    Call OpenRecordsetCon(mRsTemp, "select * from control order by prog_name", mRsAux)
    MsgBox "Transaction SETUP Under Devlopment.... Update Manualy", 64, "Message"
    MsgBox "Process Over", 64, "Message"
End Sub

Private Sub PrintReport_1179260()
    ctl_334.ReportFileName = "Database File | *.mdb"
    cbo_30c.Text = ctl_334.Value
End Sub

Private Sub Proc_011797a0()
    mField_68 = 1
End Sub
