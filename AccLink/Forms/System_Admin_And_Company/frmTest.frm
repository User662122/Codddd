VERSION 5.00
Begin VB.Form frmTest
   Caption         =   "frmTest"
   Begin MSComctlLib.ProgressBar prg_31c
   End
   Begin VB.ComboBox cbo_320
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmTest (Forms/System_Admin_And_Company/frmTest.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 14)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00735400()
    Dim rs_1c As ADODB.Recordset
    Dim vVar_11c As Variant
    Dim vVar_9c As Variant
    Dim vVar_dc As Variant
    Me = "update inf set adj_amt = 0"
    Me = "update billhist set adj_amt = 0"
    Me = "update oppayhist set adj_amt = 0"
    Me = "select * from payhist"
    Set rs_1c = New ADODB.Recordset
    Do
        Me = "update  oppayhist set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & "' " & _
            "  and tran_type = '" & vVar_dc & "' " & "  and vchno = '" & vVar_11c & "' "
        Me = "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & "' " & _
            "  and tran_type = '" & vVar_dc & "' " & "  and vchno = '" & vVar_11c & "' "
        Me = "update  billhist set adj_amt = adj_amt + " & ("update  inf set adj_amt = adj_amt + " + "") & _
            " " & "where bt = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & _
            "' " & "' " & "  and tran_type = '" & "update  inf set adj_amt = adj_amt + " & " " & _
            "where bt = '" & vVar_9c & "' " & "  and tran_type = '" & vVar_dc & "' " & "' " & _
            "  and vchno = '" & "update  inf set adj_amt = adj_amt + " & " " & "where bt = '" & vVar_9c & _
            "' " & "  and tran_type = '" & vVar_dc & "' " & "  and vchno = '" & vVar_11c & "' " & "' "
    Loop
End Sub

Private Sub SaveRecord_736860()
    Dim rs_24 As ADODB.Recordset
    mField_5c = "select * from inf " & "where (bt = 'JV' or bt = 'CB') " & _
        "  and (acc_code is null OR LEN(TRIM(acc_code))  = 0) "
    Set rs_24 = New ADODB.Recordset
    rs_24.Open "select * from inf " & "where (bt = 'JV' or bt = 'CB') " & _
        "  and (acc_code is null OR LEN(TRIM(acc_code))  = 0) ", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_24.EOF Then
            mField_5c = "select * from eff " & "where bt = '" & rs_24!bt & "' " & "  and tran_type = '" & _
                rs_24!tran_type & "' " & "  and vchno = '" & rs_24!VchNo & "' " & "Order by tran_amt"
            Set rs_24 = New ADODB.Recordset
            rs_24.Open rs_24, gCon, adOpenDynamic, adLockOptimistic
            If rs_24.RecordCount > 0 Then
                rs_24.MoveLast
                mField_6c!acc_code = rs_24!acc_code
                mField_6c.Update
            End If
            mField_6c.MoveNext
        End If
    Loop
End Sub

Private Sub QueryData_737270()
    Dim vVar_40 As Variant
    Dim vVar_90 As Variant
    Dim vVar_d0 As Variant
    mField_5c = "select * from payhist " & "where left(our_vchno,2) = 'O-'"
    Call OpenRecordsetCon(mField_58, "select * from payhist " & "where left(our_vchno,2) = 'O-'", gCon)
    Do
        mField_5c = "select * from oppayhist " & "where bt = '" & vVar_40 & "' " & "  and vchno = '" & _
            vVar_90 & "' " & "  and tran_type = '" & vVar_d0 & "'"
        Call OpenRecordsetCon(0, "select * from oppayhist " & "where bt = '" & vVar_40 & "' " & _
            "  and vchno = '" & vVar_90 & "' " & "  and tran_type = '" & vVar_d0 & "'", gCon)
    Loop
End Sub

Private Sub QueryData_738800()
    Dim rs_38 As ADODB.Recordset
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim sVar_2c As String
    Dim sVar_30 As String
    Dim sVar_34 As String
    Dim vVar_13c As Variant
    Dim vVar_9c As Variant
    Dim vVar_bc As Variant
    Dim vVar_fc As Variant
    mField_5c = "select * from item"
    Call OpenRecordsetCon(mField_44, "select * from item", gCon)
    mField_5c = "select * from control"
    Call OpenRecordsetCon(mRs, "select * from control", gCon)
    mField_8c = ""
    mField_8c = vVar_9c & Format(0, "000000000")
    mField_90 = ""
    mField_90 = vVar_9c & Format(0, "000000000")
    mField_a0 = ""
    mField_a0 = Trim(0)
    mField_5c = "Select * from inf " & "where bt = 'PU' " & "  and id_no < '9000000000' " & _
        "order by vchdate,bt,tran_type,vchno"
    Set rs_38 = New ADODB.Recordset
    mField_5c = "Select * from eff " & "where bt = 'PU' " & "order by vchno"
    Set rs_38 = New ADODB.Recordset
    mField_5c = "Select * from accbom " & "order by compon_code,parent_code"
    Set rs_38 = New ADODB.Recordset
    mField_5c = "Select * from accmst " & "order by name"
    Set rs_38 = New ADODB.Recordset
    mField_5c = "Select * from PTH " & "where bt = 'PU' " & "order by vchno"
    Set rs_38 = New ADODB.Recordset
    mField_5c = "Select * from PTL " & "where bt = 'PU' " & "order by id_no,vchno,line_no"
    Set rs_38 = New ADODB.Recordset
    mField_5c = "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & Trim(0) & "'"
    Call OpenRecordsetCon(mSql, "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & _
        Trim(0) & "'", gCon)
    mField_5c = "select * from receiptmst order by receiptdocdate,receiptdocno"
    Call OpenRecordsetCon(mRsAux, "select * from receiptmst order by receiptdocdate,receiptdocno", gCon)
    Do
        mField_9c = Format((0 + 1), "0000000000")
        mField_5c = "select * from receiptdet " & "where receiptdocno = '" & Format((0 + 1), "0000000000") & _
            "' " & "order by line_no"
        Call OpenRecordsetCon(mRsCheck, "select * from receiptdet " & "where receiptdocno = '" & _
            Format((0 + 1), "0000000000") & "' " & "order by line_no", gCon)
        mField_5c = "select * from IssueMst " & "where issuedocno = " & Format((0 + 1), "0000000000")
        Call OpenRecordsetCon(mRsTemp, "select * from IssueMst " & "where issuedocno = " & _
            Format((0 + 1), "0000000000"), gCon)
        Do
            mField_5c = "select * from itemtrn " & "where bt = '" & Format((0 + 1), "0000000000") & "' " & _
                "  and tran_type = '" & vVar_bc & "' " & "  and doc_no = '" & vVar_fc & "' " & _
                "  and ItemCode = " & vVar_13c
            Call OpenRecordsetCon(mField_48, "select * from itemtrn " & "where bt = '" & _
                Format((0 + 1), "0000000000") & "' " & "  and tran_type = '" & vVar_bc & "' " & _
                "  and doc_no = '" & vVar_fc & "' " & "  and ItemCode = " & vVar_13c, gCon)
            sVar_18 = vVar_9c & Format(0, "000000000")
        Loop
    Loop
    sVar_30 = "Job Charge"
    sVar_1c = "PU"
    Call PostLedgerVoucher()
    sVar_2c = "Job Charge"
    sVar_1c = "PU"
    Call PostLedgerVoucher()
    mField_5c = "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & Trim(0) & "' " & _
        "  and vchno = '" & rs_38 & "'"
    Call OpenRecordsetCon(mField_7c, "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '" & _
        Trim(0) & "' " & "  and vchno = '" & rs_38 & "'", gCon)
    mField_5c = "select * from billhist " & "where bt = 'PU' " & "  and tran_type = '98' " & _
        "  and vchno = '" & "'"
    Call OpenRecordsetCon(mField_80, "select * from billhist " & "where bt = 'PU' " & _
        "  and tran_type = '98' " & "  and vchno = '" & "'", gCon)
    mField_5c = "Select * from inf " & "where bt = 'PU' " & "  and vchno = '" & "' " & _
        "  and tran_type = '98' " & "order by bt,vchno"
    Set rs_38 = New ADODB.Recordset
    mField_5c = "Select * from ExcPla " & "where bt = 'PU' " & "  and vchno = '" & "' " & _
        "  and tran_type = '98' " & "  and tran_type2 = '" & Trim(0) & "' " & "order by bt,vchno"
    Set rs_38 = New ADODB.Recordset
    sVar_34 = &H4F8FDC
    sVar_30 = "Exc PLA"
    sVar_1c = "PU"
    Call PostLedgerVoucher()
    sVar_34 = &H4F8FDC
    sVar_30 = "Exc PLA"
    sVar_1c = "PU"
    Call PostLedgerVoucher()
    MsgBox "Excise PLA Code Not Define", 64, "Mesage"
    MsgBox "Job Charge Code Not Define", 64, "Mesage"
End Sub

Private Sub Proc_00743740()
    Dim rs_30 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_11c As Variant
    Dim vVar_5c As Variant
    Dim vVar_ac As Variant
    mField_5c = "select * from itemtrn "
    Set rs_30 = New ADODB.Recordset
    If rs_30 < 0 Then
        Do
            Do
                If &H4F8D20 = vVar_ac Then
                    If "RC" = vVar_5c Then
                        mField_5c = "select * from issuemst " & "where issuedocno = " & CStr(Val(vVar_5c)) & _
                            " " & "  and itemcode = " & "RC" = vVar_5c & " " & _
                            "  and format(issuedocdate,'yyyymmdd') = '" & Format(0, "yyyymmdd") & "'"
                        Set rs_30 = New ADODB.Recordset
                    Else
                        Me = " "
                        Set rs_30 = New ADODB.Recordset
                    End If
                End If
            Loop
        Loop
        mField_5c = vVar_11c
        Set rs_30 = New ADODB.Recordset
    End If
    sSqlQuery = "select * from receiptdet "
    sSqlQuery = "where receiptdocno = '"
    sSqlQuery = "Select * from PTL "
    sSqlQuery = "where bt = '"
End Sub

Private Sub AddRecord_745aa0()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_1c As Variant
    gCon.CommandTimeout = 100
    gCon.CursorLocation = adUseClient
    Me = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=c:\test.mdb;Persist Security Info=False"
    gCon.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=c:\test.mdb;Persist Security Info=False"
    Me = "select * from t1"
    Call OpenRecordset(rs_20, "select * from t1")
    Do
        rs_20.AddNew
        rs_20!SRNO = Format(vVar_1c, "0000000000")
        rs_20!Name = "Y" & Format(vVar_1c, "000000000")
        rs_20.Update
    Loop
End Sub

Private Sub QueryData_745f10()
    Dim rs_20 As ADODB.Recordset
    Dim vVar_9c As Variant
    gCon.CommandTimeout = 100
    gCon.CursorLocation = adUseClient
    Me = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=c:\test.mdb;Persist Security Info=False"
    gCon.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=c:\test.mdb;Persist Security Info=False"
    mField_5c = "select * from t1 where srno = '" & Format(50000, "0000000000") & "'"
    Call OpenRecordset(rs_20, "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=c:\test.mdb;Persist Security Info=False")
    MsgBox "Start : " & Format(Time, "HH:MI:SS") & Time & "End : " & Format(Time, "HH:MI:SS") & vVar_9c & _
        "srno : " & rs_20!SRNO & "  Name : " & rs_20!Name, 0
    mField_5c = "select a.*,b.* from t1 a, t2 b where a.srno = b.srno order by a.srno"
    Call OpenRecordset(rs_20, "select a.*,b.* from t1 a, t2 b where a.srno = b.srno order by a.srno")
    MsgBox "Start : " & Format(Time, "HH:MI:SS") & Time & "End : " & Format(Time, "HH:MI:SS"), 0
End Sub

Private Sub QueryData_7468f0()
    Dim rs_18 As ADODB.Recordset
    Dim vVar_40 As Variant
    mField_5c = "select * from eff " & "where bt = 'JV' " & "  and id_no not in (select id_no from inf " & _
        "                    where bt = 'JV') " & "order by id_no"
    Call OpenRecordset(0, 0)
    mField_5c = "select * from inf " & "where bt = 'JV' " & "order by id_no"
    Call OpenRecordset(mField_6c, "select * from inf " & "where bt = 'JV' " & "order by id_no")
    Do
        mField_5c = "select dbcr,sum(tran_amt) from eff " & "where id_no = '" & vVar_40 & "' " & _
            "  and bt = 'JV' " & "group by dbcr"
        Call OpenRecordset(rs_18, "select dbcr,sum(tran_amt) from eff " & "where id_no = '" & vVar_40 & "' " & _
            "  and bt = 'JV' " & "group by dbcr")
    Loop
    MsgBox "Over", 0
End Sub

Private Sub QueryData_747e00()
    Dim rs_7c As ADODB.Recordset
    Dim vVar_5c As Variant
    mField_5c = "select * from accbom " & "Order by compon_code,parent_code"
    Set rs_7c = New ADODB.Recordset
    rs_7c.Open "select * from accbom " & "Order by compon_code,parent_code", gCon, adOpenDynamic, adLockOptimistic
    mField_5c = "select * from accmst"
    Set rs_7c = New ADODB.Recordset
    rs_7c.Open "select * from accmst", gCon, adOpenDynamic, adLockOptimistic
    ctl_328.WindowTitle = 1
    ctl_328.Value = 2000
    ctl_328.Value = 1000
    ctl_328.Value = 3500
    ctl_328.Value = 1000
    ctl_328.Value = cbo_320.Text
    ctl_328.Value = ""
    rs_7c.MoveFirst
    rs_7c.Find "acc_code = '" & cbo_320.Text & "'"
    ctl_328.Value = ""
    If Not rs_7c.EOF Then
        ctl_328.Value = rs_7c!Name
    End If
    ctl_328.Value = "Cr. Bal"
    ctl_328.Value = "Db. Bal"
    rs_7c.MoveFirst
    If rs_7c.EOF = -1 Then
        MsgBox "No Group Found", 64, "Message"
        Do
            vVar_5c = cbo_320.Text
            Do
                If Not rs_7c.EOF Then
                    If Not ("No Group Found" <> cbo_320.Text) Then
                        vVar_5c = "No Group Found"
                        ctl_328.WindowTitle = ctl_328
                        rs_7c.Find "acc_code = '" & cbo_320!parent_code & "'"
                        ctl_328.Value = rs_7c!parent_code
                        ctl_328.Value = rs_7c!parent_code & Trim(Format(1, "JV"))
                        ctl_328.Value = ""
                        If Not rs_7c.EOF Then
                            ctl_328.Value = rs_7c!parent_code & rs_7c!Name
                            ctl_328.Value = Format(rs_7c!cl_bal, "#########0.00")
                        End If
                        rs_7c.MoveFirst
                        rs_7c.Find "compon_code = '" & "No Group Found" & "'"
                    End If
                End If
            Loop
            rs_7c.MoveNext
        Loop
    End If
End Sub
