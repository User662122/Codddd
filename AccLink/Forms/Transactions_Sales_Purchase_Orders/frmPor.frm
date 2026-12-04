VERSION 5.00
Begin VB.Form frmPor
   Caption         =   "frmPor"
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin MSComctlLib.ProgressBar prg_308
   End
   Begin VB.Label lbl_30c
   End
   Begin VB.Label lbl_310
   End
   Begin VB.Label lbl_314
   End
   Begin VB.Label lbl_318
   End
   Begin MSFlexGridLib.MSFlexGrid msf_31c
   End
   Begin MSFlexGridLib.MSFlexGrid msf_320
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmPor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPor (Forms/Transactions_Sales_Purchase_Orders/frmPor.frm)
' SQL/ADO Procs : 5 (Total Procedures in Binary: 18)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_114 As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f0 As Variant
Private mField_200 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_66 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_951f50(ByRef pArg1 As Variant)
    Dim sSqlQuery As String
    Dim sVar_28 As String
    Dim vVar_44 As Variant
    mField_58 = "select * from por2"
    Call OpenRecordset(mRsTemp, "select * from por2")
    Do
        If ctl_2fc <> 0 Then
            mRsTemp!tran_type = ""
        End If
    Loop
    Do
        mRsAux!acc_code = ""
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    mField_58 = IIf("SL", "SL", "PU") & "' "
    Call OpenRecordset(mField_54, IIf("SL", "SL", "PU") & "' ")
    Do
        If Not mField_54.EOF Then
            mField_54!print_flag = &H4F2078
            mField_54.Update
            mField_54.MoveNext
        End If
    Loop
    If pArg1 = 2 Then
        If Not ("  and a.tran_amt - a.adj_amt > 0 ") Then
            CrystalReport1.DataFiles(0) = CrystalReport1
            CrystalReport1.ReportFileName = App
            CrystalReport1.Value = gConStr
            CrystalReport1.UserName = "admin"
            CrystalReport1.Password = App & gDbPassword
            CrystalReport1.Value = "mbt;" & IIf("SL", "SL", "PU") & ";TRUE"
            CrystalReport1.Value = "mallbill;" & IIf("N", "N", &H4F2078) & ";TRUE"
            CrystalReport1.Value = vVar_44
            CrystalReport1.Value = gCompAdr2
            CrystalReport1.Value = gCompCity
            CrystalReport1.Value = Date & IIf(0, "Sales", "Purchase") & " Outstanding Report As On " & _
                Format(Date, "dd/mm/yyyy") & "'"
            sVar_28 = &H509A38
            Call Proc_007171b0()
            CrystalReport1.Action = 1
        End If
    End If
    sSqlQuery = "delete from por1"
    sSqlQuery = "delete from por2"
    sSqlQuery = "UPDATE BillHist SET Print_flag = '0'"
    sSqlQuery = "select a.*"
    sSqlQuery = "where a.acc_code = c.acc_code "
End Sub

Private Sub QueryData_954020()
    Dim vVar_3c As Variant
    Call Proc_00703b80()
    mField_58 = "select * from Control " & "where prog_name = 'POR'"
    Call OpenRecordset(mField_48, "select * from Control " & "where prog_name = 'POR'")
    If 1 = vVar_3c Then
        mField_68 = 65535
    Else
    End If
    mField_58 = "select * from por1 order by acc_code"
    Call OpenRecordset(mRsAux, "select * from por1 order by acc_code")
    mField_58 = "Select * from accmst " & "where (acc_type = '01' or acc_type = '51') " & "order by name"
    Call OpenRecordset(mRs, "Select * from accmst " & "where (acc_type = '01' or acc_type = '51') " & _
        "order by name")
    mField_58 = "select * FROM TRANTYPE  " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & "order by tran_type"
    Call OpenRecordset(mSql, "select * FROM TRANTYPE  " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & _
        "order by tran_type")
End Sub

Private Sub SaveRecord_954f20(ByRef pArg1 As Variant)
    If mField_68 = 0 Then
        mField_48!no_1 = 0
        mField_48.Update
    End If
End Sub

Private Sub QueryData_956120(ByRef pArg1 As Variant)
    If pArg1 = 0 Then
        mField_58 = "Select * from accmst " & "where (acc_type = '01' or acc_type = '51') " & "order by name"
    Else
        mField_58 = "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & "order by name"
    End If
    Call OpenRecordset(mRs, "Select * from accmst " & "where (acc_type = '02' or acc_type = '52') " & _
        "order by name")
    mField_58 = "select * FROM TRANTYPE  " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & "order by tran_type"
    Call OpenRecordset(mSql, "select * FROM TRANTYPE  " & "where bt = '" & IIf("SL", "SL", "PU") & "' " & _
        "order by tran_type")
End Sub

Private Sub QueryData_956ab0()
    Dim sVar_38 As String
    Dim vVar_38 As Variant
    Dim vVar_3c As Variant
    Dim vVar_40 As Variant
    Me = "select a.*,b.name " & "from billHist a, accmst b, por1 c " & "where a.acc_code = c.acc_code " & _
        "  and a.acc_code = b.acc_code "
    mField_58 = "select a.*,b.name " & "from billHist a, accmst b, por1 c " & _
        "where a.acc_code = c.acc_code " & "  and a.acc_code = b.acc_code " & _
        "  and a.tran_amt - a.adj_amt > 0 "
    mField_58 = "select a.*,b.name " & "from billHist a, accmst b, por1 c " & _
        "where a.acc_code = c.acc_code " & "  and a.acc_code = b.acc_code " & _
        "  and a.tran_amt - a.adj_amt > 0 " & "order by b.name,a.vchno"
    Call OpenRecordset(mRsCheck, "select a.*,b.name " & "from billHist a, accmst b, por1 c " & _
        "where a.acc_code = c.acc_code " & "  and a.acc_code = b.acc_code ")
    If mRsCheck.RecordCount <= 0 Then
        MsgBox "No Outstanding Data Exist", 64, "Message"
    End If
    sVar_38 = &H509A38
    Call GetPrintSetup()
    mField_5c = vVar_3c
    mField_64 = 8
    mField_66 = 8
    Do
        If Not mRsCheck.EOF Then
            Do
                If mRsCheck!acc_code = mRsCheck!acc_code Then
                    mField_60 = vVar_38
                    Call Proc_00705520()
                    mField_60 = vVar_3c
                    Call Proc_00705520()
                    mField_60 = vVar_3c
                    Call Proc_00705520()
                    mField_60 = vVar_3c
                    sVar_38 = "#######0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_60 = vVar_40
                    sVar_38 = "#######0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_60 = vVar_40
                    sVar_38 = "#######0.00"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mField_60 = vVar_40
                    "select a.*,b.name " & "from billHist a, accmst b, por1 c " & _
                        "where a.acc_code = c.acc_code " & "  and a.acc_code = b.acc_code ".MoveNext
                End If
            Loop
        End If
        mField_60 = ""
        Call Proc_00705520()
        mField_60 = vVar_3c
        Call Proc_00705520()
        mField_60 = vVar_3c
        Call Proc_00705520()
        mField_60 = vVar_3c
        mField_60 = ""
        sVar_38 = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_60 = vVar_40
        sVar_38 = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_60 = vVar_40
        sVar_38 = "#######0.00"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mField_60 = vVar_40
    Loop
    mField_60 = ""
    Call Proc_00705520()
    mField_60 = vVar_3c
    Call Proc_00705520()
    mField_60 = vVar_3c
    Call Proc_00705520()
    mField_60 = vVar_3c
    mField_60 = ""
    sVar_38 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_40
    sVar_38 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_40
    sVar_38 = "#######0.00"
    Call Proc_00705fd0()
    Call Proc_00705520()
    mField_60 = vVar_40
End Sub
