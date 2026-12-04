VERSION 5.00
Begin VB.Form frmIssueTWS
   Caption         =   "frmIssueTWS"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.ComboBox cbo_300
   End
   Begin VB.CommandButton cmd_310
   End
   Begin VB.CommandButton cmd_314
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.Label lbl_31c
   End
   Begin VB.CommandButton cmd_328
   End
   Begin MSFlexGridLib.MSFlexGrid msf_330
   End
   Begin VB.ComboBox cbo_338
   End
   Begin VB.ComboBox cbo_33c
   End
   Begin VB.ComboBox cbo_34c
   End
   Begin VB.ComboBox cbo_acc_code
   End
   Begin VB.ComboBox cbo_354
   End
   Begin VB.ComboBox cbo_358
   End
   Begin VB.ComboBox cbo_35c
   End
   Begin VB.TextBox txt_360
   End
   Begin VB.ComboBox cbo_370
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin Crystal.CrystalReport CrystalReport_378
   End
   Begin Crystal.CrystalReport CrystalReport_37c
   End
   Begin VB.ComboBox cbo_384
   End
   Begin Crystal.CrystalReport CrystalReport_388
   End
   Begin Crystal.CrystalReport CrystalReport_38c
   End
   Begin Crystal.CrystalReport CrystalReport_390
   End
   Begin Crystal.CrystalReport CrystalReport_394
   End
   Begin VB.ComboBox cbo_398
   End
End
Attribute VB_Name = "frmIssueTWS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmIssueTWS (Forms/Transactions_Textile_Mill_JobWork/frmIssueTWS.frm)
' SQL/ADO Procs : 29 (Total Procedures in Binary: 55)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_138 As Variant
Private mField_154 As Variant
Private mField_158 As Variant
Private mField_1b4 As Variant
Private mField_1e4 As Variant
Private mField_1e8 As Variant
Private mField_1ec As Variant
Private mField_1f4 As Variant
Private mField_204 As Variant
Private mField_2b0 As Variant
Private mField_4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_8 As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_92 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_bc As Variant
Private mField_c As Variant
Private mField_d8 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_01685730()
    If cbo_398.Value <> "" Then
        mRsTemp.MoveFirst
        cbo_acc_code.Text = cbo_398.Value
    End If
End Sub

Private Sub Proc_01685a50()
    If Not ("" = Trim(cbo_398.Value)) Then
        mRsTemp.MoveFirst
        cbo_acc_code.Text = cbo_398.Value
    End If
End Sub

Private Sub QueryData_1685f10()
    If CrystalReport_394.Value = "" Then
        If mField_a0 = 0x4f558c Then
            mField_7c = "select a.bt,a.tran_type,a.vchno,a.vchdate,a.id_no,b.line_no,b.tran_nos,b.tran_qty,b.unit_rate as RATEQTY " & _
                "from pth a, ptl b " & "where a.bt = b.bt " & "  and a.id_no = b.id_no " & _
                "  and a.bt = 'PU' " & "  and a.Acc_Code = '" & CrystalReport_390.Value & "' " & _
                "  and b.ItemCode = " & CrystalReport_394.Value & " " & "  and a.issuefull <> 'Y' "
            Call OpenRecordsetCon(mField_58, "select a.bt,a.tran_type,a.vchno,a.vchdate,a.id_no,b.line_no,b.tran_nos,b.tran_qty,b.unit_rate as RATEQTY " & _
                "from pth a, ptl b " & "where a.bt = b.bt " & "  and a.id_no = b.id_no " & _
                "  and a.bt = 'PU' " & "  and a.Acc_Code = '" & CrystalReport_390.Value & "' " & _
                "  and b.ItemCode = " & CrystalReport_394.Value & " " & "  and a.issuefull <> 'Y' ", gCon)
        End If
    End If
End Sub

Private Sub Proc_016862f0()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_394.Value)) Then
        mField_54.MoveFirst
        MsgBox "Item Name Not Found In Master", 64, "Message"
        CrystalReport_394.Value = vVar_40
    End If
End Sub

Private Sub Proc_016868f0()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_38c.Value)) Then
        If mSql.RecordCount > 0 Then
            mSql.MoveFirst
        End If
        MsgBox "Mill Name Not Found In Master", 64, "Message"
        CrystalReport_38c.Value = vVar_40
        If mField_bc = 0 Then
            If mSql!acc_code <> 0 Then
                cbo_35c.Text = Trim(cbo_acc_code)
            End If
        End If
    End If
End Sub

Private Sub PrintReport_1687020()
    Dim vVar_48 As Variant
    If CrystalReport_390.Value = "" Then
        If mField_9c <> 0 Then
            mField_7c = "select distinct ItemCode,Name from item order by name"
        Else
            mField_7c = "select distinct Item.ItemCode,Item.Name from " & _
                "(PTH INNER JOIN PTL ON (PTH.VchNo = PTL.VchNo) AND (PTH.ID_NO = PTL.ID_NO) AND (PTH.BT = PTL.BT)) " & _
                " INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "where pth.Acc_code = '" & _
                CrystalReport_390.Value & "' order by item.name"
        End If
        mField_54.Close
        Call OpenRecordsetCon(mField_54, "select distinct Item.ItemCode,Item.Name from " & _
            "(PTH INNER JOIN PTL ON (PTH.VchNo = PTL.VchNo) AND (PTH.ID_NO = PTL.ID_NO) AND (PTH.BT = PTL.BT)) " & _
            " INNER JOIN Item ON PTL.ItemCode = Item.ItemCode " & "where pth.Acc_code = '" & _
            CrystalReport_390.Value & "' order by item.name", gCon)
        CrystalReport_394.Value = vVar_48
        CrystalReport_394.ReportFileName = "ItemCode"
        If ctl_368.Value <> 0x4f52a8 Then
            CrystalReport_394.Value = vVar_48
        Else
        End If
        CrystalReport_394.Value = vVar_48
    End If
End Sub

Private Sub Proc_016874d0()
    Dim vVar_40 As Variant
    If Not ("" = Trim(CrystalReport_390.Value)) Then
        mField_4c.MoveFirst
        MsgBox "Supp.Name Not Found In Master", 64, "Message"
        CrystalReport_390.Value = vVar_40
    End If
End Sub

Private Sub Proc_01687a30()
    Dim vVar_f0 As Variant
    MsgBox "Meters cannot be blank", 64, "Item Message"
    cbo_318.AddItem Me
    If mField_92 = -1 Then
        ctl_380.Value = CStr(ctl_380.Value)
        ctl_380.Value = Format$(Val(cbo_318.Text), "######0.00")
    Else
        ctl_380.WindowTitle = ctl_380.WindowTitle
        ctl_380.Value = CStr(ctl_380.WindowTitle)
        ctl_380.Value = Format$(Val(cbo_318.Text), "######0.00")
        cbo_33c.Text = CStr(ctl_380.WindowTitle)
        cbo_338.Text = ""
        Do
            cbo_338.Text = CStr(Val(cbo_338.Text))
        Loop
    End If
    cbo_318.Text = ""
    cbo_318.AddItem vVar_f0
End Sub

Private Sub QueryData_1688840()
    mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
        "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & _
        "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & _
        mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' "
    If CrystalReport1.Value <> "" Then
        mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
            "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & _
            "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & _
            mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & _
            "  and a.millcode = '" & CrystalReport1.Value & "' "
    End If
    If CrystalReport_378.Value <> "" Then
        mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
            "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & _
            "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & _
            mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & _
            "  and a.millcode = '" & CrystalReport1.Value & "' " & "  and a.suppcode = '" & _
            CrystalReport_378.Value & "' "
    End If
    If CrystalReport_37c.Value <> "" Then
        mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
            "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & _
            "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & _
            mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & _
            "  and a.millcode = '" & CrystalReport1.Value & "' " & "  and a.suppcode = '" & _
            CrystalReport_378.Value & "' " & "  and a.itemcode = " & CrystalReport_37c.Value & " "
    End If
    If cbo_300.Text <> "" Then
        mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
            "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & _
            "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & _
            mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & _
            "  and a.millcode = '" & CrystalReport1.Value & "' " & "  and a.suppcode = '" & _
            CrystalReport_378.Value & "' " & "  and a.itemcode = " & CrystalReport_37c.Value & " " & _
            "  and trim(issuedocno) = '" & cbo_300.Text & "' "
    End If
    mField_7c = "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
        "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & _
        "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & _
        mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & _
        "  and a.millcode = '" & CrystalReport1.Value & "' " & "  and a.suppcode = '" & _
        CrystalReport_378.Value & "' " & "  and a.itemcode = " & CrystalReport_37c.Value & " " & _
        "  and trim(issuedocno) = '" & cbo_300.Text & "' " & _
        "order by format(issuedocdate,'yyyymmdd'),issuedocno"
    Call OpenRecordset(mField_74, "select a.issuedocno,a.issuedocdate,a.millcode,b.name,a.suppcode,c.name,a.itemcode,d.name,a.lotno,a.totpcs,a.totmtr,a.totamt " & _
        "from issuemst a, accmst b, accmst c, item d " & "where a.millcode = b.acc_code " & _
        "  and a.suppcode = c.acc_code " & "  and a.itemcode = d.itemcode " & "  and a.op_flag = '" & _
        mField_a0 & "' " & "  and a.bt = 'IS' " & "  and a.tran_type = '" & mField_b0 & "' " & _
        "  and a.millcode = '" & CrystalReport1.Value & "' " & "  and a.suppcode = '" & _
        CrystalReport_378.Value & "' " & "  and a.itemcode = " & CrystalReport_37c.Value & " " & _
        "  and trim(issuedocno) = '" & cbo_300.Text & "' " & _
        "order by format(issuedocdate,'yyyymmdd'),issuedocno")
End Sub

Private Sub Proc_0168a030()
    ctl_380.WindowTitle = 1
    Do
        cbo_318.Text = CStr(Val(0))
        cbo_318.Text = ""
    Loop
    cbo_33c.Text = CStr(0)
    cbo_338.Text = CStr(Val(0))
    cbo_33c.AddItem -1
End Sub

Public Sub cmdPrint_Click()
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    If ctl_368.Value <> "INQ." Then
        CrystalReport_388.DataFiles(-36) = gDataPath & "Accurate.mdb"
        CrystalReport_388.ReportFileName = App.Path & "\Reports\IssueChallan.rpt"
        CrystalReport_388.SelectionFormula = "{IssueMst.IssueDocNo} = " & CStr(Val(cbo_acc_code.Text))
        CrystalReport_388.Action = 1
    Else
        MsgBox "First Save this Challan", 64, "Print Message"
    End If
    sVar_30 = "cmdPrint_Click"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_0168ad80()
    Dim vVar_24 As Variant
    On Error GoTo ErrHandler
    If mField_74.RecordCount > 0 Then
        mRsTemp.MoveFirst
        mRsTemp.Find "IssueDocNo = " & vVar_24
        If mRsTemp.EOF Then
            mRsTemp.MoveLast
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmIssueTWS", "Proc_0168ad80", Err.Number, Err.Description)
End Sub

Public Sub flexSel_DblClick()
    Dim sSqlQuery As String
    Dim sVar_34 As String
    On Error GoTo ErrHandler
    Me = CStr(Val(cbo_384.Value)) & " " & "  and issuedocno = 0 "
    Call OpenRecordsetCon(CStr(Val(cbo_384.Value)) & " " & "  and issuedocno = 0 ", CStr(Val(cbo_384.Value)) & _
        " " & "  and issuedocno = 0 ", CStr(Val(cbo_384.Value)) & " " & "  and issuedocno = 0 ")
    Do
        If Not mField_6c.EOF Then
            mField_6c.MoveNext
            mField_78 = 65535
        End If
    Loop
    cbo_358.Text = cbo_384.Value
    MsgBox "Details for the current taka was note enter on the time of purchase." & vbCrLf & _
        "Do you want to enter piece details now ?", 36, "Details"
    cbo_33c.Text = cbo_384.Value
    cbo_338.Text = cbo_384.Value
    If MsgBox "Details for the current taka was note enter on the time of purchase." & vbCrLf & "Do you want to enter piece details now ?", 36, "Details" = 7 Then
        cbo_33c.AddItem 0
    Else
        cbo_318.AddItem 0
        cbo_33c.Text = cbo_384.Value
        cbo_338.Text = cbo_384.Value
        cbo_33c.AddItem 0
        sVar_34 = "flexSel_DblClick"
    End If
    sSqlQuery = "select * from takadet "
    sSqlQuery = "where bt = '"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub PrintReport_168d6b0()
    Dim vVar_b4 As Variant
    ctl_380.SelectionFormula = 1
    mField_90 = ctl_380
    MsgBox "Do You Want To Edit Current Taka", 36, "Confirmation"
    If MsgBox "Do You Want To Edit Current Taka", 36, "Confirmation" <> 6 Then
        If ctl_380.Value = 0 Then
            mField_92 = 65535
            cbo_318.Text = ctl_380.Value
            cbo_318.AddItem vVar_b4
            MsgBox "Do You Want To Delete Current Taka", 292, "Confirmation"
            If MsgBox "Do You Want To Delete Current Taka", 292, "Confirmation" <> 6 Then
                If ctl_380.Value = 0 Then
                    If ctl_380.WindowTitle <> 2 Then
                        ctl_380.WindowTitle = 1
                    Else
                    End If
                    Do
                        If mField_80 <> 0 Then
                            ctl_380.Value = mField_80
                        End If
                    Loop
                End If
            End If
        End If
    End If
End Sub

Public Sub Form_KeyDown()
    Dim sVar_30 As String
    Dim vVar_b4 As Variant
    On Error GoTo ErrHandler
    If 0x1893150 = 10 Then
        If "CBOSUPP" = UCase(0) Then
            Call Proc_00708900()
        End If
    End If
    If 0x1893170 = New Object Then
        mField_4c.Requery
        CrystalReport_390.Value = vVar_b4
        CrystalReport_390.ReportFileName = "Acc_Code"
        CrystalReport_378.Value = vVar_b4
        CrystalReport_378.ReportFileName = "Acc_Code"
        mSql.Requery
        CrystalReport_38c.Value = vVar_b4
        CrystalReport_38c.ReportFileName = "Acc_Code"
        CrystalReport1.Value = vVar_b4
        CrystalReport1.ReportFileName = "Acc_Code"
        mField_54.Requery
        CrystalReport_37c.Value = vVar_b4
        CrystalReport_37c.ReportFileName = "ItemCode"
        mField_5c.Requery
        CrystalReport_394.Value = vVar_b4
        CrystalReport_394.ReportFileName = "ItemCode"
    Else
        If Me = gVar_1893180 Then
            If "CBOSUPP" = UCase(CrystalReport_394) Then
                MsgBox "Do You Want To Add New Master ?", 36, "Selection"
                If MsgBox "Do You Want To Add New Master ?", 36, "Selection" <> 6 Then
                    mField_4c.Requery
                    CrystalReport_390.Value = vVar_b4
                    CrystalReport_390.ReportFileName = "acc_Code"
                Else
                    If "CBOITEM" = UCase(New Object) Then
                        MsgBox "Do You Want To Add New Item ?", 36, "Selection"
                        If MsgBox "Do You Want To Add New Item ?", 36, "Selection" <> 6 Then
                            mField_54.Requery
                            mField_58.Requery
                            mField_5c.Requery
                            CrystalReport_394.Value = vVar_b4
                            CrystalReport_394.ReportFileName = "ItemCode"
                        Else
                            MsgBox "Do You Want To Add New Mill ?", 36, "Selection"
                            mSql.Requery
                            CrystalReport_38c.Value = vVar_b4
                            CrystalReport_38c.ReportFileName = "Acc_Code"
                            Call Proc_007074d0()
                            mRsAux.MoveFirst
                            sVar_30 = "Form_KeyDown"
                        End If
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Form_Load()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_4c As Variant
    Dim vVar_90 As Variant
    On Error GoTo ErrHandler
    Call Proc_00703b80()
    Call Proc_00706a40()
    Call OpenConnection()
    Me = gDefaultTranType
    sVar_28 = "Mill Issue"
    Call CheckUserFormRights()
    Me = 0x4f558c
    MsgBox "Issue Without Purchase", 36, "Op. Issue"
    If MsgBox "Issue Without Purchase", 36, "Op. Issue" <> 6 Then
        mField_9c = 65535
    Else
    End If
    Me = 0x4f558c
    mField_9c = 65535
    Me = 0x5041f8
    Me = "select * from control"
    Call OpenRecordsetCon("select * from control", "select * from control", "select * from control")
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'TWSTAKAIS'"
    If mRsAux.EOF Then
        mRsAux.AddNew
        mRsAux!prog_name = "select * from control"
        mRsAux!no_1 = 0
        mRsAux.Update
        mRsAux.Requery
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'TWSTAKAIS'"
    End If
    If 1 = vVar_4c Then
        mField_bc = 65535
    Else
    End If
    mRsAux.MoveFirst
    mRsAux.Find "prog_name = 'IT-AC-IN'"
    If mRsAux.EOF Then
        mRsAux.AddNew
        mRsAux!prog_name = 80
        mRsAux!Series = 112
        mRsAux.Update
        mRsAux.Requery
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'IT-AC-IN'"
    End If
    If 0x4f783c = vVar_4c Then
        mField_a4 = 65535
        mRsAux.MoveFirst
        mRsAux.Find "prog_name = 'RECTRNTYPE'"
        Me = "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & Trim(vVar_4c) & "'"
        Call OpenRecordsetCon("select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & _
            Trim(vVar_4c) & "'", "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & _
            Trim(vVar_4c) & "'", "select * from trantype " & "where bt = 'PU' " & "  and tran_type = '" & _
            Trim(vVar_4c) & "'")
        If mRsCheck.RecordCount > 0 Then
            Me = 0
            If mField_a8 = "" Then
                MsgBox "BOOK Not Connect With A/c Code", 64, "Foirst Define A/c"
            End If
        Else
            MsgBox "BOOK Not Connect With A/c Code", 64, "Foirst Define A/c"
        End If
    Else
    End If
    Me = "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"
    Call OpenRecordsetCon("select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "'", "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "'", "select * from trantype " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'")
    Me = "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & _
        "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo"
    Call OpenRecordsetCon("select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo")
    Me = "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & _
        "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo"
    Call OpenRecordsetCon("select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo,SrNo", "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo,SrNo", "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo")
    Me = "select * from AccMst " & "where (Acc_type = '02') " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code"
    Call OpenRecordsetCon("select * from AccMst " & "where (Acc_type = '02') " & "  and grp_flag <> 'Y' " & _
        "order by name,Acc_Code", "select * from AccMst " & "where (Acc_type = '02') " & _
        "  and grp_flag <> 'Y' " & "order by name,Acc_Code", "select * from AccMst " & _
        "where (Acc_type = '02') " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code")
    CrystalReport_390.Value = vVar_90
    CrystalReport_390.ReportFileName = "Acc_Code"
    CrystalReport_378.Value = vVar_90
    CrystalReport_378.ReportFileName = "Acc_Code"
    Me = "select * from AccMst " & "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code"
    Call OpenRecordsetCon("select * from AccMst " & "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & _
        "order by name,Acc_Code", "select * from AccMst " & "where Acc_type = '52' " & _
        "  and grp_flag <> 'Y' " & "order by name,Acc_Code", "select * from AccMst " & _
        "where Acc_type = '52' " & "  and grp_flag <> 'Y' " & "order by name,Acc_Code")
    CrystalReport_38c.Value = vVar_90
    CrystalReport_38c.ReportFileName = "Acc_Code"
    CrystalReport1.Value = vVar_90
    CrystalReport1.ReportFileName = "Acc_Code"
    Me = "select * from Item order by name"
    Call OpenRecordsetCon("select * from Item order by name", "select * from Item order by name", gCon)
    CrystalReport_37c.Value = vVar_90
    CrystalReport_37c.ReportFileName = "ItemCode"
    Me = "select * from Item order by name"
    Call OpenRecordsetCon("select * from Item order by name", "select * from Item order by name", "select * from Item order by name")
    Call OpenRecordsetCon("select * from Item order by name", "select * from Item order by name", gCon)
    CrystalReport_394.Value = vVar_90
    CrystalReport_394.ReportFileName = "ItemCode"
    Me = "select * from Item order by ItemCode"
    Call OpenRecordsetCon("select * from Item order by ItemCode", "select * from Item order by ItemCode", "select * from Item order by ItemCode")
    If mRsTemp.RecordCount > 0 Then
        mRsTemp.MoveLast
    End If
    ctl_380.WindowTitle = 1
    Call Proc_00705630()
    If mRsTemp.BOF = -1 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    Else
        Call Proc_00707b50()
    End If
    sVar_34 = "Form Load"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_01694400()
    If ctl_368.Value <> "INQ." Then
        MsgBox "Last Transaction Not Ended", 64, "Exit Message"
    Else
        mRs.Close
    End If
End Sub

Public Sub Repl_Data()
    Dim sVar_38 As String
    On Error GoTo ErrHandler
    mRs.BeginTrans
    mField_5c.MoveFirst
    mField_5c.Find "ItemCode = " & CStr(Val(CrystalReport_394.Value))
    mField_5c!QtypcsIssue = 28
    mField_5c!QtyPcsClStock = 92
    mField_5c!QtyMtrIssue = 156
    mField_5c!QtyMtrClStock = 220
    mField_5c!cl_st = 284
    mField_5c!0x4f8ea4 = 348
    mField_5c.Update
    mField_5c.MoveFirst
    mField_5c.Find "ItemCode = " & CrystalReport_394.Value
    mField_5c!QtypcsIssue = 444
    mField_5c!QtyPcsClStock = 492
    mField_5c!QtyMtrIssue = 540
    mField_5c!QtyMtrClStock = 588
    mField_5c!cl_st = 636
    mField_5c!0x4f8ea4 = 684
    mField_5c.Update
    Me = "select * from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "  and doc_no = '" & cbo_acc_code.Text & "' " & "  and ItemCode = " & _
        CStr(Val(CrystalReport_394.Value))
    Call OpenRecordsetCon("select * from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & _
        "' " & "  and doc_no = '" & cbo_acc_code.Text & "' " & "  and ItemCode = " & _
        CStr(Val(CrystalReport_394.Value)), "select * from itemtrn " & "where bt = 'IS' " & _
        "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & cbo_acc_code.Text & "' " & _
        "  and ItemCode = " & CStr(Val(CrystalReport_394.Value)), "select * from itemtrn " & _
        "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "  and doc_no = '" & _
        cbo_acc_code.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_394.Value)))
    If mField_60.RecordCount <= 0 Then
        mField_60.AddNew
    End If
    mField_60!uid = 780
    mField_60!id_no = 812
    mField_60!itemcode = 844
    mField_60!bt = 876
    mField_60!tran_type = 908
    mField_60!doc_no = 940
    mField_60!doc_date = 972
    mField_60!tran_date = 1004
    mField_60!old_bal = 1036
    mField_60!tran_qty = 1068
    mField_60!new_bal = 1116
    mField_60!acc_code = 1148
    mField_60!acc_code = 1196
    mField_60!tran_qty_nos = 1228
    mField_60.Update
    mRsTemp!issuedocno = 1292
    mRsTemp!uid = 1324
    mRsTemp!IssueDocDate = 1356
    mRsTemp!MillCode = 1388
    mRsTemp!SuppCode = 1420
    mRsTemp!itemcode = 1452
    mRsTemp!ChlnNo = 1484
    mRsTemp!ChlnDate = 1516
    mRsTemp!lotno = 1548
    mRsTemp!totPcs = 1580
    mRsTemp!totMtr = 1612
    mRsTemp!Rate = 1644
    mRsTemp!uom = 1668
    mRsTemp!uom = 1692
    mRsTemp!totAmt = 1724
    mRsTemp!Narr = 1756
    mRsTemp!op_flag = 1788
    mRsTemp!bt = 1820
    mRsTemp!tran_type = 1852
    mRsTemp.Update
    Me = "Delete * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & _
        cbo_acc_code.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"
    mRs.Execute mField_7c
    Do
        mField_48.AddNew
        mField_48!issuedocno = 1924
        mField_48!uid = 1956
        mField_48!IssueDocDate = 1988
        mField_48!SRNO = 2020
        mField_48!0x4f899c = 2084
        mField_48!op_flag = 2116
        mField_48!bt = 2148
        mField_48!tran_type = 2180
        mField_48.Update
    Loop
    If "EDIT" = UCase(ctl_368.Value) Then
        Me = "select * from takadet " & "where issuedocno = " & CStr(Val(Trim(cbo_acc_code)))
        Call OpenRecordsetCon("select * from takadet " & "where issuedocno = " & _
            CStr(Val(Trim(cbo_acc_code))), "select * from takadet " & "where issuedocno = " & _
            CStr(Val(Trim(cbo_acc_code))), "select * from takadet " & "where issuedocno = " & _
            CStr(Val(Trim(cbo_acc_code))))
    End If
    Do
        If mField_6c.RecordCount > 0 Then
            mField_6c.MoveFirst
        End If
        Do
            If Not mField_6c.EOF Then
                If Val(ctl_380.Value) = 0 Then
                    mField_6c!issuedocno = 2272
                    mField_6c!SRNO = 2304
                    mField_6c.Update
                Else
                    mField_6c.MoveNext
                End If
            End If
        Loop
    Loop
    If 0 <> "" Then
        Me = "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & "'"
        Call OpenRecordsetCon("select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & _
            "  and id_no = '" & "'", "select * from takadet " & "where issuedocno = 0   " & _
            "  and bt = 'PU' " & "  and id_no = '" & "'", "select * from takadet " & _
            "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & "'")
        If mField_70.RecordCount <= 0 Then
            Me = "update pth set issuefull = 'Y' " & "where bt = 'PU' " & "  and id_no = '" & "'"
        Else
            Me = "update pth set issuefull = 'N' " & "where bt = 'PU' " & "  and id_no = '" & "'"
        End If
        mRs.Execute mField_7c
    End If
    mRs.CommitTrans
    Me = "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  and bt = 'IS' " & _
        "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo"
    Call OpenRecordsetCon("select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo,SrNo", "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
        "order by IssueDocNo,SrNo", "select * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & _
        "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & "order by IssueDocNo,SrNo")
    sVar_38 = "Repl_Data"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Data_Assign()
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_4c As Variant
    Dim vVar_70 As Variant
    On Error GoTo ErrHandler
    Call Proc_00705d30()
    If mRsTemp.RecordCount <= 0 Then
        sVar_28 = "10000000001"
        Call Proc_00706fc0()
    End If
    Call Proc_00707b50()
    cbo_acc_code.Text = ""
    CrystalReport_38c.Value = vVar_70
    CrystalReport_390.Value = vVar_70
    CrystalReport_394.Value = vVar_70
    cbo_354.Text = ""
    cbo_35c.Text = ""
    cbo_33c.Text = ""
    cbo_338.Text = ""
    cbo_358.Text = ""
    txt_360.Text = ""
    cbo_34c.Text = ""
    If mField_48.RecordCount > 0 Then
        mField_48.MoveFirst
    End If
    ctl_380.WindowTitle = 1
    Do
        If Not mField_48.EOF Then
            If vVar_4c = 0 Then
                ctl_380.WindowTitle = ctl_380.WindowTitle
                ctl_380.Value = CStr(ctl_380.WindowTitle)
                ctl_380.Value = Format$(Val(ctl_380), "######0.00")
            End If
            mField_48.MoveNext
        End If
    Loop
    Call Proc_00707b50()
    sVar_34 = "Data_Assign"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Add_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_88 As Variant
    On Error GoTo ErrHandler
    If mSql.RecordCount <= 0 Then
        MsgBox "No MILL Data Found In Master", 64, "Message"
    End If
    sVar_24 = "00011000001"
    Call Proc_00706fc0()
    If 0 = 0x1893128 Then
        Call Proc_00705d30()
    End If
    Call Proc_00705630()
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "IssueDocNo" & "'"
    cbo_acc_code.Text = (0 + 1)
    0 = 0xdbba0
    mRsAux.Update
    cbo_acc_code.Text = (0 + 1)
    cbo_354.Text = CStr(Val(cbo_acc_code.Text))
    cbo_acc_code.AddItem -1
    CrystalReport_390.Value = vVar_88
    CrystalReport_394.Value = vVar_88
    cbo_33c.Text = CStr(Val(gVar_1893260))
    cbo_338.Text = CStr(Val(gVar_1893260))
    cbo_358.Text = CStr(Val(gVar_1893260))
    cbo_35c.Text = ""
    CrystalReport_38c.Value = vVar_88
    sVar_30 = "Add_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Edit_Pro()
    Dim sVar_24 As String
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    If CrystalReport_394.Value <> "" Then
        MsgBox "Select Item", 64, "Blank IemCode"
    Else
        sVar_24 = "00011000001"
        Call Proc_00706fc0()
        Call Proc_00705630()
        sVar_30 = "Edit_Pro"
    End If
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Delete_Pro()
    Dim sVar_34 As String
    Dim vVar_54 As Variant
    Dim vVar_5c As Variant
    On Error GoTo ErrHandler
    If 0 > vVar_54 Then
        MsgBox "Finish Item Already Receive Against Current Issue", 64, "Message"
    End If
    MsgBox "Do You Want To Delete Current Record", 36, "Delete Message"
    mRs.BeginTrans
    If CrystalReport_394.Value <> "" Then
        MsgBox "Select Item", 64, "Blank IemCode"
    End If
    mField_5c.MoveFirst
    mField_5c.Find "ItemCode = " & CrystalReport_394.Value
    mField_5c!QtypcsIssue = 12
    mField_5c!QtyPcsClStock = 60
    mField_5c!QtyMtrIssue = 108
    mField_5c!QtyMtrClStock = 156
    mField_5c!cl_st = 204
    mField_5c!0x4f8ea4 = 252
    mField_5c.Update
    Me = "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '99' " & "  and doc_no = '" & _
        cbo_acc_code.Text & "' " & "  and ItemCode = " & CStr(Val(CrystalReport_394.Value))
    mRs.Execute mField_7c
    mRs.Execute "Delete * from IssueDet " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & _
        cbo_acc_code.Text & " "
    mRsTemp.Delete
    Me = "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_acc_code.Text)) & " "
    Call OpenRecordsetCon("select * from takadet " & "where issuedocno = " & CStr(Val(cbo_acc_code.Text)) & _
        " ", "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_acc_code.Text)) & _
        " ", "select * from takadet " & "where issuedocno = " & CStr(Val(cbo_acc_code.Text)) & " ")
    Do
        If Not mField_70.EOF Then
            mField_70!issuedocno = 332
            mField_70!SRNO = 364
            mField_70.Update
            mField_70.MoveNext
        End If
    Loop
    If CrystalReport_394 <> "" Then
        Me = "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & _
            CrystalReport_394 & "'"
        Call OpenRecordsetCon("select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & _
            "  and id_no = '" & CrystalReport_394 & "'", "select * from takadet " & _
            "where issuedocno = 0   " & "  and bt = 'PU' " & "  and id_no = '" & CrystalReport_394 & _
            "'", "select * from takadet " & "where issuedocno = 0   " & "  and bt = 'PU' " & _
            "  and id_no = '" & CrystalReport_394 & "'")
        If mField_70.RecordCount <= 0 Then
            Me = "update pth set issuefull = 'Y' " & "where bt = 'PU' " & "  and id_no = '" & _
                CrystalReport_394 & "'"
        Else
            Me = "update pth set issuefull = 'N' " & "where bt = 'PU' " & "  and id_no = '" & _
                CrystalReport_394 & "'"
        End If
        mRs.Execute mField_7c
    End If
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "IssueDocNo" & "'"
    If Val(cbo_acc_code.Text) = CrystalReport_394 Then
        vVar_5c = (CrystalReport_394 - 1)
        mRsAux.Update
    End If
    If Val(cbo_acc_code.Text) = CrystalReport_394 Then
        vVar_5c = (CrystalReport_394 - 1)
        mRsAux.Update
    End If
    Call Proc_00705d30()
    mRs.CommitTrans
    If mRsTemp.EOF = -1 Then
        If mRsTemp.RecordCount > 0 Then
            mRsTemp.MoveLast
        End If
    End If
    sVar_34 = "Delete_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Cancel_Pro()
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    Call Proc_00705630()
    Call Proc_0070dd40(ctl_364, 0)
    sVar_30 = "Cancel_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Public Sub Save_Pro()
    Dim rs_50 As ADODB.Recordset
    Dim sVar_30 As String
    Dim vVar_14c As Variant
    Dim vVar_54 As Variant
    Dim vVar_78 As Variant
    Dim vVar_a8 As Variant
    On Error GoTo ErrHandler
    MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    If "" = Trim(cbo_acc_code) Then
        MsgBox "Issue Document No cannot be blank", 64, "Message"
        cbo_acc_code.AddItem vVar_14c
    End If
    If CrystalReport_390.Value <> "" Then
        MsgBox "Supplier cannot be blank", 64, "Message"
    End If
    If CrystalReport_38c.Value <> "" Then
        MsgBox "Mill cannot be blank", 64, "Message"
    End If
    If CrystalReport_394.Value <> "" Then
        MsgBox "Item cannot be blank", 64, "Message"
    End If
    If "" <> Trim(cbo_35c) Then
        Me = "Select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And MillCode = '" & _
            CrystalReport_38c.Value & "' " & "  and LotNo = '" & Trim(cbo_35c) & "' " & "  and bt = 'IS' " & _
            "  and tran_type = '" & mField_b0 & "'"
        Set rs_50 = New ADODB.Recordset
        mField_68.Open mField_7c, -28, adOpenDynamic, adLockOptimistic
        If mField_68.RecordCount > 0 Then
            If "" <> Trim(cbo_acc_code) Then
                If Val(cbo_acc_code.Text) <> vVar_54 Then
                    MsgBox vVar_78 & vVar_a8 & "] is already used for  Mill [" & CrystalReport_38c.Value & _
                        0x56f608, 64, "Duplicate Lot No"
                    cbo_35c.AddItem "This Lot No ["
                End If
            End If
        End If
        mField_68.Close
    End If
    Me = "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & "  And IssueDocNo = " & _
        cbo_acc_code.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & mField_b0 & "'"
    Call OpenRecordsetCon("select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  And IssueDocNo = " & cbo_acc_code.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & _
        mField_b0 & "'", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  And IssueDocNo = " & cbo_acc_code.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & _
        mField_b0 & "'", "select * from IssueMst " & "where op_flag = '" & mField_a0 & "' " & _
        "  And IssueDocNo = " & cbo_acc_code.Text & " " & "  and bt = 'IS' " & "  and tran_type = '" & _
        mField_b0 & "'")
    If mField_44.BOF = -1 Then
    Else
        MsgBox "Duplicate Issue Document No Found In Master", 64, "Save Message"
        cbo_acc_code.AddItem 0
    End If
    mRsTemp.AddNew
    mRsTemp.Requery
    mRsAux.MoveFirst
    mRsAux.Find "Prog_Name = '" & "IssueDocNo" & "'"
    If cbo_acc_code > Val(cbo_acc_code.Text) Then
        cbo_acc_code = Val(cbo_acc_code.Text)
        mRsAux.Update
    End If
    If cbo_acc_code > Val(cbo_acc_code.Text) Then
        cbo_acc_code = Val(cbo_acc_code.Text)
        mRsCheck.Update
    End If
    If cbo_acc_code > Val(cbo_acc_code.Text) Then
        cbo_acc_code = Val(cbo_acc_code.Text)
        mRsAux.Update
    End If
    If ctl_368.Value <> "Edit" Then
        Me = "delete from itemtrn " & "where bt = 'IS' " & "  and tran_type = '" & mField_b0 & "' " & _
            "  and doc_no = '" & cbo_acc_code.Text & "' "
        mRs.Execute mField_7c
    End If
    Call Proc_00705630()
    mRsTemp.MoveLast
    Call Proc_0070dd40(ctl_364, 0)
    sVar_30 = "Save_Pro"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_016a9d40()
    mRsTemp.MoveFirst
End Sub

Private Sub Proc_016aa080()
    mRsTemp.MoveLast
End Sub

Private Sub Proc_016aa470()
    If Not ("" = Trim(cbo_acc_code)) Then
        If mRsTemp.RecordCount > 0 Then
            mRsTemp.MoveFirst
        End If
        mRsTemp.Find "issuedocno = " & CStr(Val(cbo_acc_code.Text))
        If Not mRsTemp.EOF Then
            MsgBox "Issue Doc No. Allready Exist", 64, "Message"
        End If
    End If
End Sub

Public Sub FinalAmtCalc()
    Dim sVar_30 As String
    On Error GoTo ErrHandler
    If ctl_380.WindowTitle <> 1 Then
        cbo_33c.Text = CStr(0)
        cbo_338.Text = CStr(0)
        txt_360.Text = CStr(0)
    End If
    Do
        cbo_33c.Text = CStr(Val(cbo_33c.Text))
        cbo_338.Text = CStr(Val(cbo_338.Text))
    Loop
    cbo_33c.Text = Format$(cbo_33c, "######0.00")
    cbo_338.Text = Format$(cbo_338, "######0.00")
    txt_360.Text = CStr(Val(cbo_33c.Text))
    txt_360.Text = CStr(Val(cbo_338.Text))
    txt_360.Text = Format$(txt_360, "######0.00")
    sVar_30 = "FinalAmtCalc"
    Exit Sub
ErrHandler:
    Call Error_Log()
End Sub

Private Sub Proc_016abec0()
    ctl_380.WindowTitle = 1
End Sub
