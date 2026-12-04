VERSION 5.00
Begin VB.Form frmBrmNew
   Caption         =   "frmBrmNew"
   Begin VB.ComboBox cbo_2fc
   End
   Begin MSComCtl2.DTPicker dtp_304
   End
   Begin VB.TextBox txt_30c
   End
End
Attribute VB_Name = "frmBrmNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBrmNew (Forms/Transactions_Banking_JV_Cash/frmBrmNew.frm)
' SQL/ADO Procs : 10 (Total Procedures in Binary: 23)
' =============================================================================

Private mField_10c As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00813420()
    Dim sVar_18 As String
    If gCon < 0 Then
        gCon.RollbackTrans
    End If
    sVar_18 = "00000000001"
    Call Proc_00706fc0()
    mField_4c = 65535
End Sub

Private Sub Proc_00813740()
    Dim sVar_18 As String
    sVar_18 = "00011100001"
    Call Proc_00706fc0()
    gCon.BeginTrans
End Sub

Private Sub Proc_008138b0()
    mRs.MoveFirst
    mRs.Find "name = '" & ctl_328.Value & "'"
    If mRs.EOF Then
        MsgBox "Account Name Not Found In Master", 64, "Message"
    Else
    End If
End Sub

Private Sub Proc_00813ca0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    Dim sVar_18 As String
    If pArg2 = 4 Then
        Call Proc_007074d0()
        If gCon < 0 Then
            Call Proc_007074d0()
            gCon.CommitTrans
        End If
        sVar_18 = "00000000001"
        Call Proc_00706fc0()
        mField_4c = 65535
        Call Proc_007074d0()
    End If
End Sub

Private Sub PrintReport_814300()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_18 As String
    Call Proc_00703b80()
    mField_48 = "Select * from accmst " & "where acc_type = '03' " & "order by name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from accmst " & "where acc_type = '03' " & _
        "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_328.ReportFileName = "acc_code"
    sVar_18 = "00000000001"
    Call Proc_00706fc0()
    dtp_304.Value = dtp_304
    mField_4c = 65535
End Sub

Private Sub QueryData_8148d0()
    mField_48 = "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,b.refno " & _
        "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & ctl_328.Value & "' " & _
        "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & _
        "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & _
        "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "  and c.acc_code = a.acc_code " & _
        "order by format(b.vchdate,'yyyymmdd'),b.bt,b.refno,a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno"
    Call OpenRecordset(mRsCheck, "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,b.refno " & _
        "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & ctl_328.Value & "' " & _
        "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & "  and a.id_no = d.id_no " & _
        "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & "  and b.tran_type = d.tran_type " & _
        "  and a.line_no = d.line_no " & "  and format(b.vchdate,'yyyymmdd') between '" & _
        Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "  and c.acc_code = a.acc_code " & _
        "order by format(b.vchdate,'yyyymmdd'),b.bt,b.refno,a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno")
    mField_48 = "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no " & _
        "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & _
        ctl_328.Value & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno"
    Call OpenRecordset(mRsTemp, "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no " & _
        "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & _
        ctl_328.Value & "' " & "  and format(a.vchdate,'yyyymmdd') between '" & _
        Format(ctl_31c.Text, "yyyymmdd") & "' and '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "order by format(a.vchdate,'yyyymmdd'),a.vchno,format(a.chqdate,'yyyymmdd'),a.chqno")
    ctl_324.WindowTitle = 1
    ctl_324.Value = "Type"
    ctl_324.Value = "Chq Date"
    ctl_324.Value = "Chq. No"
    ctl_324.Value = "Receipt"
    ctl_324.Value = "Payment"
    ctl_324.Value = "Bank Date"
    ctl_324.Value = "Vch. No"
    ctl_324.Value = "Vch. Date"
    ctl_324.Value = "Account Name"
    ctl_324.Value = "Acc Code"
    ctl_324.Value = "Id No"
    ctl_324.Value = "OP-Flag"
    ctl_324.Value = "Ref.No"
    ctl_324.Value = 600
    ctl_324.Value = 1500
    ctl_324.Value = 1300
    ctl_324.Value = 1500
    ctl_324.Value = 1200
    ctl_324.Value = 1100
    ctl_324.Value = 2000
    ctl_324.Value = 0
    ctl_324.Value = 1000
    Do
        ctl_324.WindowTitle = ctl_324.WindowTitle
        ctl_324.Value = mRsTemp!bt
        ctl_324.Value = mRsTemp!ChqDate
        ctl_324.Value = mRsTemp!ChqNo
        If "RE" = mRsTemp!bt Then
            ctl_324.Value = mRsTemp!tran_amt
        Else
            ctl_324.Value = mRsTemp!tran_amt
        End If
        ctl_324.Value = mRsTemp!bankdate
        ctl_324.Value = mRsTemp!VchNo
        ctl_324.Value = mRsTemp!vchdate
        ctl_324.Value = mRsTemp!Name
        ctl_324.Value = mRsTemp!acc_code2
        ctl_324.Value = mRsTemp!id_no
        ctl_324.Value = 0x5041f8
        mRsTemp.MoveNext
    Loop
    Do
        Do
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = mRsCheck!bt
            ctl_324.Value = mRsCheck!ChqDate
            ctl_324.Value = mRsCheck!ChqNo
            If "RE" = mRsCheck!bt Then
                ctl_324.Value = mRsCheck!tran_amt
            Else
                ctl_324.Value = mRsCheck!tran_amt
            End If
            ctl_324.Value = mRsCheck!bankdate
            ctl_324.Value = mRsCheck!VchNo
            ctl_324.Value = mRsCheck!vchdate
            ctl_324.Value = mRsCheck!Name
            ctl_324.Value = mRsCheck!acc_code
            ctl_324.Value = mRsCheck!id_no
            ctl_324.Value = " "
            ctl_324.Value = mRsCheck!refno
            mRsCheck.MoveNext
        Loop
        ctl_324.WindowTitle = ctl_324.WindowTitle
        ctl_324.Value = "SLIP TOTAL"
        ctl_324.Value = Format((0 + mRsCheck!tran_amt), "#######0.00")
    Loop
End Sub

Private Sub QueryData_81b3b0()
    Dim sSql_ac As String
    Do
        If 1 <= 0 Then
            If ctl_324.Value <> 0x5041f8 Then
                If ctl_324.Value <> ctl_324.Value Then
                    If "" = Trim(ctl_320.Text) Then
                        Me = "update opbank " & "set bankdate = null " & "where bt = '" & ctl_324.Value & _
                            "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & _
                            ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & _
                            "  and acc_code = '" & ctl_328.Value & "'"
                    Else
                        sSql_ac = "update opbank " & "set bankdate = '" & ctl_320.Text & "' " & _
                            "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                            "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & _
                            "' " & "  and acc_code = '" & ctl_328.Value & "'"
                    End If
                    If ctl_324.Value <> ctl_324.Value Then
                        If "" = Trim(ctl_320.Text) Then
                            Me = "update effline " & "set bankdate = null " & "where bt = '" & ctl_324.Value & _
                                "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code = '" & _
                                ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & "' " & _
                                "  and chqno = '" & ctl_324.Value & "'"
                        Else
                            Me = "update effline " & "set bankdate = '" & ctl_320.Text & "' " & _
                                "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & _
                                "' " & "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & _
                                ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "'"
                        End If
                        gCon.Execute "update effline " & "set bankdate = '" & ctl_320.Text & "' " & _
                            "where bt = '" & ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                            "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & _
                            "' " & "  and chqno = '" & ctl_324.Value & "'"
                    Else
                    End If
                End If
            End If
        End If
    Loop
End Sub

Private Sub QueryData_81caf0()
    Dim vVar_90 As Variant
    Do
        If ctl_324.Value <> 0x5041f8 Then
            If ctl_324.Value <> ctl_324.Value Then
                If "" = Trim(cbo_2fc) Then
                    Me = "update opbank " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & _
                        "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & _
                        "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & _
                        ctl_328.Value & "'"
                Else
                    Call Proc_00706420()
                    Me = vVar_90 & "update opbank " & "set bankdate = '" & "' " & "where bt = '" & _
                        ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                        "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & _
                        "' " & "  and acc_code = '" & ctl_328.Value & "'"
                End If
                gCon.Execute vVar_90 & "update opbank " & "set bankdate = '" & "' " & "where bt = '" & _
                    ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & _
                    ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & _
                    ctl_328.Value & "'"
                Do
                    ctl_324.Value = cbo_2fc.Text
                Loop
                If ctl_324.Value <> ctl_324.Value Then
                    If "" = Trim(cbo_2fc) Then
                        mField_48 = "update effline " & "set bankdate = null " & "where bt = '" & _
                            ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                            "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & _
                            "' " & "  and chqno = '" & ctl_324.Value & "'"
                    Else
                        Call Proc_00706420()
                        mField_48 = vVar_90 & "update effline " & "set bankdate = '" & "' " & "where bt = '" & _
                            ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                            "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & _
                            "' " & "  and chqno = '" & ctl_324.Value & "'"
                    End If
                    gCon.Execute vVar_90 & "update opbank " & "set bankdate = '" & "' " & "where bt = '" & _
                        ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                        "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & _
                        "' " & "  and acc_code = '" & ctl_328.Value & "'"
                    Do
                        ctl_324.Value = cbo_2fc.Text
                    Loop
                End If
            End If
        End If
    Loop
End Sub

Private Sub QueryData_81e860()
    Do
        If ctl_324.Value <> 0x5041f8 Then
            If ctl_324.Value <> ctl_324.Value Then
                If "" = Trim(ctl_320.Text) Then
                    Me = "update opbank " & "set bankdate = null " & "where bt = '" & ctl_324.Value & "' " & _
                        "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & _
                        "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & _
                        ctl_328.Value & "'"
                Else
                    Me = 100 & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & ctl_324.Value & _
                        "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & _
                        ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & "' " & _
                        "  and acc_code = '" & ctl_328.Value & "'"
                End If
                gCon.Execute 100 & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & ctl_324.Value & _
                    "' " & "  and vchno = '" & ctl_324.Value & "' " & "  and acc_code2 = '" & ctl_324.Value & _
                    "' " & "  and chqno = '" & ctl_324.Value & "' " & "  and acc_code = '" & ctl_328.Value & _
                    "'"
                Do
                    ctl_324.Value = ctl_320.Text
                Loop
                If ctl_324.Value <> ctl_324.Value Then
                    If "" = Trim(ctl_320.Text) Then
                        mField_48 = "update effline " & "set bankdate = null " & "where bt = '" & _
                            ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                            "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & _
                            "' " & "  and chqno = '" & ctl_324.Value & "'"
                    Else
                        mField_48 = 100 & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & _
                            ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                            "  and acc_code = '" & ctl_324.Value & "' " & "  and id_no = '" & ctl_324.Value & _
                            "' " & "  and chqno = '" & ctl_324.Value & "'"
                    End If
                    gCon.Execute 100 & "set bankdate = '" & ctl_320.Text & "' " & "where bt = '" & _
                        ctl_324.Value & "' " & "  and vchno = '" & ctl_324.Value & "' " & _
                        "  and acc_code2 = '" & ctl_324.Value & "' " & "  and chqno = '" & ctl_324.Value & _
                        "' " & "  and acc_code = '" & ctl_328.Value & "'"
                    Do
                        ctl_324.Value = ctl_320.Text
                    Loop
                End If
            End If
        End If
    Loop
End Sub

Private Sub QueryData_820d40()
    Me = "SELECT Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, " & _
        "       Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT " & "From eff " & "where acc_code = '" & _
        ctl_328.Value & "'" & "  and format(vchdate,'yyyymmdd') < '" & Format(ctl_318.Text, "yyyymmdd") & _
        "' "
    Call OpenRecordset(mField_44, "SELECT Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, " & _
        "       Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT " & "From eff " & "where acc_code = '" & _
        ctl_328.Value & "'" & "  and format(vchdate,'yyyymmdd') < '" & Format(ctl_318.Text, "yyyymmdd") & _
        "' ")
    Call Proc_00707580()
    Me = "select a.bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
        "from effline a, inf b, accmst c, eff d " & "where b.acc_code = '" & ctl_328.Value & "' " & _
        "  and a.bt <> 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
        "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
        "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' "
    Me = mField_48 & "union " & _
        "select iif(d.dbcr = 'D','RE','PA') as bt,a.bankname,a.chqno,a.chqdate,d.tran_amt,a.bankdate,a.vchno,b.vchdate,c.name,a.acc_code,a.id_no,a.tran_type " & _
        "from effline a, inf b, accmst c, eff d " & "where d.acc_code = '" & ctl_328.Value & "' " & _
        "  and a.bt = 'CB' " & "  and a.bt = b.bt " & "  and a.vchno = b.vchno " & _
        "  and a.id_no = d.id_no " & "  and a.bt = d.bt " & "  and a.vchno = d.vchno " & _
        "  and b.tran_type = d.tran_type " & "  and a.line_no = d.line_no " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "  and c.acc_code = a.acc_code " & _
        "  and format(b.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & "' "
    mField_48 = mField_48 & "union " & _
        "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type " & _
        "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & _
        ctl_328.Value & "' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & _
        "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "order by 1,4,7,3,4"
    Call OpenRecordset(mRsAux, mField_48 & "union " & _
        "select a.bt,' ' as bankname,a.chqno,a.chqdate,a.tran_amt,a.bankdate,a.vchno,a.vchdate,b.name,a.acc_code2,' ' as id_no,a.tran_type " & _
        "from opbank a, accmst b " & "where a.acc_code2 = b.acc_code " & "  and a.acc_code = '" & _
        ctl_328.Value & "' " & "  and format(a.vchdate,'yyyymmdd') <= '" & Format(ctl_318.Text, "yyyymmdd") & _
        "' " & "  and (format(a.bankdate,'yyyymmdd') > '" & Format(ctl_318.Text, "yyyymmdd") & "' " & _
        "        or trim(a.bankdate) = '' or isnull(a.bankdate)) " & "order by 1,4,7,3,4")
End Sub
