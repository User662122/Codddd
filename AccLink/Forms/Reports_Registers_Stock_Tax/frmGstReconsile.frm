VERSION 5.00
Begin VB.Form frmGstReconsile
   Caption         =   "frmGstReconsile"
   Begin MSComctlLib.ListView lvw_2fc
   End
   Begin MSComctlLib.ProgressBar prg_304
   End
   Begin MSComctlLib.ProgressBar prg_318
   End
   Begin VB.Label lbl_320
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmGstReconsile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmGstReconsile (Forms/Reports_Registers_Stock_Tax/frmGstReconsile.frm)
' SQL/ADO Procs : 14 (Total Procedures in Binary: 29)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_86 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_c0 As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_0185b880()
    mField_5c.MoveFirst
    mField_5c.Find "name = '" & ctl_348.Value & "'"
End Sub

Private Sub Proc_0185ba50()
    mField_5c.MoveFirst
    mField_5c.Find "name = '" & ctl_348.Value & "'"
    If mField_5c.EOF = -1 Then
        MsgBox "Account Not Found In Master", 64, "Message"
    End If
End Sub

Private Sub Proc_0185bcf0()
    mField_60.MoveFirst
    mField_60.Find "name = '" & ctl_348.Value & "'"
End Sub

Private Sub Proc_0185bec0()
    If Not ("" = Trim(ctl_34c.Value)) Then
        mField_60.MoveFirst
        mField_60.Find "name = '" & ctl_34c.Value & "'"
        If mField_60.EOF = -1 Then
            MsgBox "Account Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_0185c1f0()
    mField_64.MoveFirst
    mField_64.Find "name = '" & ctl_348.Value & "'"
End Sub

Private Sub Proc_0185c3c0()
    If Not ("" = Trim(ctl_350.Value)) Then
        mField_64.MoveFirst
        mField_64.Find "name = '" & ctl_350.Value & "'"
        If mField_64.EOF = -1 Then
            MsgBox "Account Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_0185c790()
    If CrystalReport1.Value = "" Then
        mRsAux.MoveFirst
        mRsAux.Find "name = '" & CrystalReport1.Value & "'"
        If mRsAux.EOF Then
            MsgBox "Tax Code Not Found In Master", 64, "Message"
        End If
    End If
End Sub

Private Sub Proc_0185caa0()
    If lvw_2fc <> 0 Then
        Call OpenConnection()
    Else
    End If
End Sub

Private Sub QueryData_185cd90()
    Dim rs_144 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_244 As Variant
    Set rs_144 = New ADODB.Recordset
    rs_144.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    ctl_344.WindowTitle = 1
    ctl_344.Value = "Date"
    ctl_344.Value = "Bill.No"
    ctl_344.Value = "Party Name"
    ctl_344.Value = "Gst Date"
    ctl_344.Value = "Taxable Amt"
    ctl_344.Value = "SGST %"
    ctl_344.Value = "SGST Amt"
    ctl_344.Value = "CGST %"
    ctl_344.Value = "CGST Amt"
    ctl_344.Value = "IGST %"
    ctl_344.Value = "IGST Amt"
    ctl_344.Value = "Bill AMt"
    ctl_344.Value = "Tran Type"
    ctl_344.Value = "Vch No"
    ctl_344.Value = "ID.NO"
    ctl_344.Value = 1200
    ctl_344.Value = 2000
    ctl_344.Value = 1200
    ctl_344.Value = 0
    Do
        mField_6c = rs_144!taxcode
        mRsAux.MoveFirst
        ctl_344.WindowTitle = ctl_344.WindowTitle
        ctl_344.Value = ""
        ctl_344.Value = rs_144!taxcode & " " & rs_144!Name
        Do
            Set rs_144 = New ADODB.Recordset
            rs_144.Open gSql, gCon, adOpenDynamic, adLockOptimistic
            Set rs_144 = New ADODB.Recordset
            rs_144.Open gSql, gCon, adOpenDynamic, adLockOptimistic
            ctl_344.WindowTitle = ctl_344.WindowTitle
            ctl_344.Value = Format(rs_144!refdate!vchdate, "dd-Mmm-yyyy")
            ctl_344.Value = vVar_244!refno
            ctl_344.Value = rs_144!pname
            ctl_344.Value = Format(rs_144!gstdate, "dd-Mmm-yyyy")
            ctl_344.Value = CStr((((rs_144!NetAmt - Val(rs_144!SGST)) - Val(rs_144!CGST)) - Val(rs_144!IGST)))
            ctl_344.Value = CStr(Val(rs_144!SGST))
            ctl_344.Value = CStr(Val(rs_144!CGST))
            ctl_344.Value = CStr(Val(rs_144!IGST))
            ctl_344.Value = CStr(Val(rs_144!NetAmt))
            ctl_344.Value = rs_144!tran_type
            ctl_344.Value = rs_144!VchNo
            ctl_344.Value = rs_144!id_no
            rs_144.MoveNext
        Loop
        If ctl_344.WindowTitle = 23333 Then
            ctl_344.WindowTitle = ctl_344.WindowTitle
            ctl_344.Value = ""
            ctl_344.Value = "TOTAL FOR " & rs_144!Name
            ctl_344.Value = ""
            ctl_344.Value = CStr(0)
            ctl_344.Value = ""
            ctl_344.Value = CStr(Val(rs_144!SGST))
            ctl_344.Value = ""
            ctl_344.Value = CStr(Val(rs_144!CGST))
            ctl_344.Value = ""
            ctl_344.Value = CStr(Val(rs_144!IGST))
            ctl_344.Value = CStr(Val(rs_144!NetAmt))
            ctl_344.WindowTitle = ctl_344.WindowTitle
        End If
    Loop
    MsgBox "Too Many Data... Please Select Small date Range", 0
    ctl_344.WindowTitle = ctl_344.WindowTitle
    ctl_344.Value = ""
    ctl_344.Value = "GRAND TOTAL"
    ctl_344.Value = ""
    ctl_344.Value = CStr(0)
    ctl_344.Value = ""
    ctl_344.Value = CStr(Val(rs_144!SGST))
    ctl_344.Value = ""
    ctl_344.Value = CStr(Val(rs_144!CGST))
    ctl_344.Value = ""
    ctl_344.Value = CStr(Val(rs_144!IGST))
    ctl_344.Value = CStr(0)
    sSqlQuery = "select a.*,b.name as PNAME ,c.name as TNAME "
    sSqlQuery = "where a.bt = '"
    sSqlQuery = "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "select a.*,b.name as PNAME "
    sSqlQuery = "order by format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub QueryData_18659c0()
    Dim rs_144 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_244 As Variant
    Set rs_144 = New ADODB.Recordset
    rs_144.Open gSql, mRs, adOpenDynamic, adLockOptimistic
    ctl_344.WindowTitle = 1
    ctl_344.Value = "Date"
    ctl_344.Value = "Bill.No"
    ctl_344.Value = "Party Name"
    ctl_344.Value = "Gst Date"
    ctl_344.Value = "Taxable Amt"
    ctl_344.Value = "SGST %"
    ctl_344.Value = "SGST Amt"
    ctl_344.Value = "CGST %"
    ctl_344.Value = "CGST Amt"
    ctl_344.Value = "IGST %"
    ctl_344.Value = "IGST Amt"
    ctl_344.Value = "Bill AMt"
    ctl_344.Value = "Tran Type"
    ctl_344.Value = "Vch No"
    ctl_344.Value = "ID.NO"
    ctl_344.Value = 1200
    ctl_344.Value = 2000
    ctl_344.Value = 1200
    ctl_344.Value = 0
    Do
        mField_6c = rs_144!taxcode
        mRsAux.MoveFirst
        ctl_344.WindowTitle = ctl_344.WindowTitle
        ctl_344.Value = ""
        ctl_344.Value = rs_144!taxcode & " " & rs_144!Name
        Do
            Set rs_144 = New ADODB.Recordset
            rs_144.Open gSql, mRs, adOpenDynamic, adLockOptimistic
            Set rs_144 = New ADODB.Recordset
            rs_144.Open gSql, mRs, adOpenDynamic, adLockOptimistic
            ctl_344.WindowTitle = ctl_344.WindowTitle
            ctl_344.Value = Format(rs_144!refdate!vchdate, "dd-Mmm-yyyy")
            ctl_344.Value = vVar_244!refno
            ctl_344.Value = rs_144!pname
            ctl_344.Value = Format(rs_144!gstdate, "dd-Mmm-yyyy")
            ctl_344.Value = CStr((((rs_144!NetAmt - Val(rs_144!SGST)) - Val(rs_144!CGST)) - Val(rs_144!IGST)))
            ctl_344.Value = CStr(Val(rs_144!SGST))
            ctl_344.Value = CStr(Val(rs_144!CGST))
            ctl_344.Value = CStr(Val(rs_144!IGST))
            ctl_344.Value = CStr(Val(rs_144!NetAmt))
            ctl_344.Value = rs_144!tran_type
            ctl_344.Value = rs_144!VchNo
            ctl_344.Value = rs_144!id_no
            rs_144.MoveNext
        Loop
        If ctl_344.WindowTitle = 23333 Then
            ctl_344.WindowTitle = ctl_344.WindowTitle
            ctl_344.Value = ""
            ctl_344.Value = "TOTAL FOR " & rs_144!Name
            ctl_344.Value = ""
            ctl_344.Value = CStr(0)
            ctl_344.Value = ""
            ctl_344.Value = CStr(Val(rs_144!SGST))
            ctl_344.Value = ""
            ctl_344.Value = CStr(Val(rs_144!CGST))
            ctl_344.Value = ""
            ctl_344.Value = CStr(Val(rs_144!IGST))
            ctl_344.Value = CStr(Val(rs_144!NetAmt))
            ctl_344.WindowTitle = ctl_344.WindowTitle
        End If
    Loop
    MsgBox "Too Many Data... Please Select Small date Range", 0
    ctl_344.WindowTitle = ctl_344.WindowTitle
    ctl_344.Value = ""
    ctl_344.Value = "GRAND TOTAL"
    ctl_344.Value = ""
    ctl_344.Value = CStr(0)
    ctl_344.Value = ""
    ctl_344.Value = CStr(Val(rs_144!SGST))
    ctl_344.Value = ""
    ctl_344.Value = CStr(Val(rs_144!CGST))
    ctl_344.Value = ""
    ctl_344.Value = CStr(Val(rs_144!IGST))
    ctl_344.Value = CStr(0)
    sSqlQuery = "select a.*,b.name as PNAME ,c.name as TNAME "
    sSqlQuery = "where a.bt = '"
    sSqlQuery = "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "select a.*,b.name as PNAME "
    sSqlQuery = "order by format(a.vchdate,'yyyymmdd'),a.vchno"
End Sub

Private Sub SaveRecord_186eb90()
    Dim rs_40 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_d8 As Variant
    Dim vVar_e8 As Variant
    If Me <> 0 Then
        If ctl_348.Value <> "" Then
            MsgBox "Please Select SGST/CGST/IGST Account From List", 64, "Message"
        End If
    End If
    gCon.BeginTrans
    Do
        If ctl_344.Value <> ctl_344.Value Then
            If "" = Trim(ctl_330.Text) Then
                gCon.Execute gSql
            End If
        End If
        gCon.Execute gSql
    Loop
    Set rs_40 = New ADODB.Recordset
    rs_40.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Do
        If 0 = rs_40!addons Then
            Set rs_40 = New ADODB.Recordset
            rs_40.Open gSql, gCon, adOpenDynamic, adLockOptimistic
            If 0 = rs_40!addons Then
                rs_40!acc_code = mField_5c!acc_code
                rs_40!vchdate = ctl_330.Text
                rs_40.Update
            Else
                If rs_40!addons = rs_40!addons Then
                    vVar_e8!acc_code = mField_60!acc_code
                    vVar_e8!vchdate = ctl_330.Text
                    vVar_e8.Update
                    rs_40!acc_code = mField_60!acc_code
                Else
                    If rs_40!addons = rs_40!addons Then
                        vVar_d8!acc_code = mField_64!acc_code
                        vVar_d8!vchdate = ctl_330.Text
                        vVar_d8.Update
                        rs_40!acc_code = mField_64!acc_code
                        rs_40.Update
                    End If
                End If
            End If
        End If
    Loop
    gCon.CommitTrans
    MsgBox "Data Save", vVar_d8
    sSqlQuery = "where bt = '"
    sSqlQuery = "select * from pthl "
    sSqlQuery = "select * from eff "
End Sub

Private Sub PrintReport_18711d0()
    Dim rs_20 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_68 As Variant
    Call OpenRecordset(mField_58, gSql)
    mField_58.MoveFirst
    mField_88 = 0!addons
    Set rs_20 = New ADODB.Recordset
    rs_20.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_20 = New ADODB.Recordset
    rs_20.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_20 = New ADODB.Recordset
    rs_20.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Call OpenRecordsetCon(mRsAux, gSql, gCon)
    CrystalReport1.Value = vVar_68
    CrystalReport1.ReportFileName = "Taxcode"
    CrystalReport1.Value = vVar_68
    mField_7c = "SALES"
    mField_80 = "PENDING"
    sSqlQuery = "select * from Addons "
    sSqlQuery = "order by name"
    sSqlQuery = "Select * from accmst "
    sSqlQuery = "where grp_flag <> 'Y' "
    sSqlQuery = "select * from taxcode order by taxcode"
End Sub

Private Sub QueryData_1872990()
    Dim rs_1a0 As ADODB.Recordset
    Dim sSqlQuery As String
    Set rs_1a0 = New ADODB.Recordset
    rs_1a0.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_1a0 = New ADODB.Recordset
    rs_1a0.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_1a0 = New ADODB.Recordset
    rs_1a0.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_1a0 = New ADODB.Recordset
    ctl_344.WindowTitle = 3
    ctl_344.Value = "TOTAL"
    ctl_344.Value = "PENDING"
    ctl_344.Value = "Tax Code"
    ctl_344.Value = "Taxable Amt"
    ctl_344.Value = "SGST Amt"
    ctl_344.Value = "CGST Amt"
    ctl_344.Value = "IGST Amt"
    ctl_344.Value = "Bill AMt"
    ctl_344.Value = "Taxable Amt"
    ctl_344.Value = "SGST Amt"
    ctl_344.Value = "CGST Amt"
    ctl_344.Value = "IGST Amt"
    ctl_344.Value = "Bill AMt"
    ctl_344.Value = -1
    Do
        mField_6c = rs_1a0!taxcode
        mRsAux.MoveFirst
        ctl_344.WindowTitle = ctl_344.WindowTitle
        ctl_344.Value = rs_1a0!taxcode & " " & rs_1a0!Name
        ctl_344.Value = CStr(0)
        ctl_344.Value = CStr(Val(""))
        ctl_344.Value = CStr(((("bt = '" & rs_1a0!Name & _
            "' and " - Val("")) - Val(Trim("yyyymmdd"))) - Val("bt = '" & rs_1a0!Name & "' and " & _
            "vchno = '" & Trim("yyyymmdd") & "' and " & "tran_type = '")))
        ctl_344.Value = CStr(Val(""))
        ctl_344.WindowTitle = ctl_344.WindowTitle
    Loop
    ctl_344.WindowTitle = ctl_344.WindowTitle
    ctl_344.Value = "TOTAL"
    ctl_344.Value = CStr(0)
    ctl_344.Value = CStr(Val(""))
    ctl_344.Value = CStr(0)
    ctl_344.Value = CStr(((("bt = '" & rs_1a0!Name & _
        "' and " - Val("")) - Val(Trim("yyyymmdd"))) - Val("bt = '" & rs_1a0!Name & "' and " & "vchno = '" & _
        Trim("yyyymmdd") & "' and " & "tran_type = '")))
    ctl_344.Value = CStr(0)
    ctl_344.Value = CStr(Val(""))
    ctl_344.Value = CStr(0)
    ctl_344.Value = CStr(Val(""))
    sSqlQuery = "select a.*,b.name as PNAME ,c.name as TNAME "
    sSqlQuery = "where a.bt = '"
    sSqlQuery = "order by a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "select a.*,b.name as PNAME "
    sSqlQuery = "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "select c.*,b.cat_desc  "
End Sub

Private Sub QueryData_187a100()
    Dim rs_1f4 As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_334 As Variant
    MsgBox "Detai (YES) / Summary (NO)", 36, "YES - DETAIL     NO - SUMMARY"
    Set rs_1f4 = New ADODB.Recordset
    rs_1f4.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_1f4 = New ADODB.Recordset
    rs_1f4.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_1f4 = New ADODB.Recordset
    rs_1f4.Open gSql, gCon, adOpenDynamic, adLockOptimistic
    Set rs_1f4 = New ADODB.Recordset
    ctl_344.WindowTitle = 3
    ctl_344.Value = "TOTAL"
    ctl_344.Value = "PENDING"
    ctl_344.Value = "Party Name"
    ctl_344.Value = "Tax Name"
    ctl_344.Value = "Taxable Amt"
    ctl_344.Value = "SGST Amt"
    ctl_344.Value = "CGST Amt"
    ctl_344.Value = "IGST Amt"
    ctl_344.Value = "Bill AMt"
    ctl_344.Value = "Taxable Amt"
    ctl_344.Value = "SGST Amt"
    ctl_344.Value = "CGST Amt"
    ctl_344.Value = "IGST Amt"
    ctl_344.Value = "Bill AMt"
    ctl_344.Value = "Inv.No"
    ctl_344.Value = "Inv.Date"
    ctl_344.Value = -1
    Do
        mField_70 = rs_1f4!acc_code
        mField_74 = rs_1f4!pname
        ctl_344.WindowTitle = ctl_344.WindowTitle
        ctl_344.Value = rs_1f4!pname
        Do
            mField_6c = rs_1f4!taxcode
            mRsAux.MoveFirst
            Do
                rs_1f4.Filter = gSql
                ctl_344.WindowTitle = ctl_344.WindowTitle
                ctl_344.Value = rs_1f4!taxcode & " " & rs_1f4!Name
                ctl_344.Value = CStr((((rs_1f4!NetAmt - Val(rs_1f4!SGST)) - Val(rs_1f4!CGST)) - Val(rs_1f4!IGST)))
                ctl_344.Value = CStr(Val(rs_1f4!SGST))
                ctl_344.Value = CStr(Val(rs_1f4!CGST))
                ctl_344.Value = CStr(Val(rs_1f4!IGST))
                ctl_344.Value = CStr(Val(rs_1f4!NetAmt))
                If IsNull(rs_1f4!gstdate) Then
                    ctl_344.Value = CStr((((rs_1f4!NetAmt - Val(rs_1f4!SGST)) - Val(rs_1f4!CGST)) - Val(rs_1f4!IGST)))
                    ctl_344.Value = CStr(Val(rs_1f4!SGST))
                    ctl_344.Value = CStr(Val(rs_1f4!CGST))
                    ctl_344.Value = CStr(Val(rs_1f4!IGST))
                    ctl_344.Value = CStr(Val(rs_1f4!NetAmt))
                End If
                ctl_344.Value = vVar_334!refno
                ctl_344.Value = Format(rs_1f4!refdate!vchdate, "dd-Mmm-yyyy")
                rs_1f4.MoveNext
            Loop
            ctl_344.WindowTitle = ctl_344.WindowTitle
            If -1 <> 0 Then
                ctl_344.Value = "Total"
            Else
                ctl_344.Value = rs_1f4!taxcode & " " & rs_1f4!Name
            End If
            ctl_344.Value = CStr(0)
            ctl_344.Value = CStr(Val(rs_1f4!SGST))
            ctl_344.Value = CStr(Val(rs_1f4!CGST))
            ctl_344.Value = CStr(Val(rs_1f4!IGST))
            ctl_344.Value = CStr(Val(rs_1f4!NetAmt))
            ctl_344.Value = CStr((((rs_1f4!NetAmt - Val(rs_1f4!SGST)) - Val(rs_1f4!CGST)) - Val(rs_1f4!IGST)))
            ctl_344.Value = CStr(Val(rs_1f4!SGST))
            ctl_344.Value = CStr(Val(rs_1f4!CGST))
            ctl_344.Value = CStr(Val(rs_1f4!IGST))
            ctl_344.Value = CStr(Val(rs_1f4!NetAmt))
        Loop
        ctl_344.WindowTitle = ctl_344.WindowTitle
        ctl_344.Value = "TOTAL "
        ctl_344.Value = CStr(0)
        ctl_344.Value = CStr(Val(rs_1f4!SGST))
        ctl_344.Value = CStr(Val(rs_1f4!CGST))
        ctl_344.Value = CStr(Val(rs_1f4!IGST))
        ctl_344.Value = CStr(0)
        ctl_344.Value = CStr(Val(rs_1f4!SGST))
        ctl_344.Value = CStr(Val(rs_1f4!CGST))
        ctl_344.Value = CStr(0)
        ctl_344.Value = CStr(Val(rs_1f4!NetAmt))
        ctl_344.WindowTitle = ctl_344.WindowTitle
    Loop
    ctl_344.WindowTitle = ctl_344.WindowTitle
    ctl_344.Value = "TOTAL"
    ctl_344.Value = CStr(0)
    ctl_344.Value = CStr(Val(rs_1f4!CGST))
    ctl_344.Value = CStr(0)
    ctl_344.Value = CStr(Val(rs_1f4!NetAmt))
    sSqlQuery = "select a.*,b.name as PNAME ,c.name as TNAME "
    sSqlQuery = "where a.bt = '"
    sSqlQuery = "order by b.name,a.taxcode,format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "select a.*,b.name as PNAME "
    sSqlQuery = "order by format(a.vchdate,'yyyymmdd'),a.vchno"
    sSqlQuery = "select c.*,b.cat_desc  "
End Sub
