VERSION 5.00
Begin VB.Form FrmBarCodePrint
   Caption         =   "FrmBarCodePrint"
   Begin VB.Label lbl_304
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.ComboBox cbo_320
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin VB.CheckBox chk_338
   End
   Begin Crystal.CrystalReport CrystalReport_33c
   End
End
Attribute VB_Name = "FrmBarCodePrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmBarCodePrint (Forms/Transactions_Textile_Mill_JobWork/FrmBarCodePrint.frm)
' SQL/ADO Procs : 10 (Total Procedures in Binary: 20)
' =============================================================================

Private mField_1a4 As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_68 As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_dc As Variant
Private mRs As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0167dff0()
    MsgBox "Insert Qty for transfer or select Another item.", 64
    cbo_320.AddItem Me
    MsgBox "This item is already in list." & vbCrLf & _
        "If you want to change qty then click on cell and change the figure. ", 64
    cbo_320.Text = ""
    ctl_334.WindowTitle = mField_54
    ctl_334.Value = CrystalReport_33c.Value
    ctl_334.Value = CStr(Val(cbo_320.Text))
    cbo_320.Text = ""
End Sub

Private Sub Proc_0167eab0()
    Dim rs_18 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_18 = New ADODB.Recordset
    MsgBox "Not a single Record Saved...!", 64
    sSqlQuery = "select * from LastSavedBar order by ItemCode"
End Sub

Private Sub DeleteRecord_167edc0()
    Dim sSqlQuery As String
    Dim vVar_38 As Variant
    Dim vVar_d8 As Variant
    If ctl_334.WindowTitle <> 2 Then
        If ctl_334.Value <> "" Then
            MsgBox "Not a Singel Record Found for Print..!", 64
        Else
        End If
        gCon.Execute "Delete from stickrPrn"
        If 0 > Len(Trim(cbo_318.Text)) Then
            Do
                If 1 <= 0 Then
                    gCon.Execute gSql
                End If
            Loop
        End If
    End If
    Do
        If 1 <= ctl_334.WindowTitle Then
            Do
                If 1 <= ctl_334.Value Then
                    gCon.Execute gSql
                End If
            Loop
        End If
    Loop
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\BarPrn.rpt"
    CrystalReport1.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport1.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport1.Value = "mCompAdr2 =  '" & IIf("" = Trim(gCompAdr3), "", gCompAdr3 & "'") & gCompCity & "'"
    CrystalReport1.Value = "mChrttitle =''"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = Trim(gCompAdr3) & gDbPassword
    CrystalReport1.Destination = 0
    CrystalReport1.WindowState = 2
    CrystalReport1.Value = vVar_d8
    CrystalReport1.Value = vVar_38
    CrystalReport1.Value = vVar_d8
    CrystalReport1.Action = 1
    sSqlQuery = "insert into stickrPrn values (0,'')"
    sSqlQuery = "insert into stickrPrn values ( "
End Sub

Private Sub DeleteRecord_1680160()
    Dim sSqlQuery As String
    If ctl_334.WindowTitle <> 2 Then
        If ctl_334.Value <> "" Then
            MsgBox "Not a Singel Record Found for Save..!", 64
        Else
        End If
        gCon.Execute "Delete from LastSavedBar"
        Do
            If 1 <= ctl_334.WindowTitle Then
                gCon.Execute gSql
            End If
        Loop
    End If
    MsgBox "Record Saved Successfully...!", 64
    sSqlQuery = "insert into LastSavedBar values ( ' "
End Sub

Private Sub QueryData_1680b20()
    Dim cn_24 As ADODB.Connection
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_24 = New ADODB.Recordset
    Call Proc_00703b80()
    Set cn_24 = New ADODB.Connection
    Call OpenConnection()
    Set rs_24 = New ADODB.Recordset
    Call OpenRecordset(rs_24, gSql)
    Do
        mRsTemp = "Y" & chk_338!catno
        rs_24.MoveNext
    Loop
    sSqlQuery = "select * from catmast order by cat_desc"
End Sub

Private Sub PrintReport_1681480()
    Dim rs_24 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_48 As Variant
    mField_48 = ""
    Do
        mField_48 = Mid(0, 2, Len(0))
    Loop
    If "'" = Trim(Right(Mid(0, 2, Len(0)), 3)) Then
        mField_48 = Left(Mid(0, 2, Len(0)), Len(Mid(0, 2, Len(0))))
    End If
    Set rs_24 = New ADODB.Recordset
    rs_24.Open gSql, mRs, adOpenDynamic, adLockOptimistic
    If rs_24.RecordCount > 0 Then
        CrystalReport_33c.Value = vVar_48
        CrystalReport_33c.ReportFileName = "code"
    Else
        MsgBox "No Item found for this category..!", 64
    End If
    sSqlQuery = "select  itemcode as code ,name,0 as Qty,Cl_st as Closing  from item where CatNo in ( "
    sSqlQuery = " ) order by Name"
    sSqlQuery = "select  itemcode as code ,name,0 as Qty,Cl_st as Closing  from item order by Name"
End Sub

Private Sub Proc_01681e20()
    ctl_334.WindowTitle = 2
    ctl_334.Value = 0
    ctl_334.Value = 1
    ctl_334.Value = ctl_334
    ctl_334.Value = 1000
    ctl_334.Value = "Code"
    ctl_334.Value = "Item"
    ctl_334.Value = 0x568418
End Sub

Private Sub Proc_01682620(ByRef pArg1 As Variant)
    If pArg1 = 46 Then
        If ctl_334.Value = 0 Then
            Do
                If ctl_334.Value <= ctl_334.WindowTitle Then
                    ctl_334.Value = ctl_334.Value
                End If
            Loop
        End If
        mField_54 = mField_54
        ctl_334.WindowTitle = mField_54
    End If
End Sub

Private Sub Proc_01683190(ByRef pArg1 As Variant)
    Dim rs_18 As ADODB.Recordset
    Dim sSqlQuery As String
    If 0 > Len(Trim(pArg1)) Then
        Set rs_18 = New ADODB.Recordset
    End If
    sSqlQuery = "select ItemCode from item where Name = '"
End Sub

Private Sub Proc_016834b0(ByRef pArg1 As Variant)
    Dim rs_18 As ADODB.Recordset
    Dim sSqlQuery As String
    If 0 > Len(Trim(pArg1)) Then
        Set rs_18 = New ADODB.Recordset
    End If
    sSqlQuery = "select Name from item where ItemCode = "
End Sub
