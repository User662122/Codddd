VERSION 5.00
Begin VB.Form frmRenumber
   Caption         =   "frmRenumber"
   Begin MSComCtl2.DTPicker dtp_300
   End
   Begin VB.TextBox txt_tran_type
   End
End
Attribute VB_Name = "frmRenumber"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmRenumber (Forms/System_Admin_And_Company/frmRenumber.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_100 As Variant
Private mField_1c8 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4e As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_a04160()
    Dim rs_48 As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_270 As String
    Dim vVar_1c As Variant
    MsgBox "Do You Want To Process For Renumbering ? ", 36, "Confirmation"
    gCon.BeginTrans
    mField_44 = "update trantype set print_sel = ''"
    gCon.Execute "update trantype set print_sel = ''"
    mField_4e = 1
    Do
        If ctl_310.Value <> "Y" Then
            If ctl_310.Value <> "" Then
                mField_44 = "update trantype " & "set print_sel = 'R' " & "where bt = '" & ctl_310.Value & _
                    "' " & "  and tran_type = '" & ctl_310.Value & "' "
                gCon.Execute "update trantype " & "set print_sel = 'R' " & "where bt = '" & ctl_310.Value & _
                    "' " & "  and tran_type = '" & ctl_310.Value & "' "
            End If
        End If
        mField_4e = "update trantype " & "set print_sel = 'R' " & "where bt = '" & ctl_310.Value & "' " & _
            "  and tran_type = '" & ctl_310.Value & "' "
    Loop
    mField_44 = "update itemtrn set new_vch_no  = doc_no "
    gCon.Execute "update itemtrn set new_vch_no  = doc_no "
    mField_44 = "update payhist " & "set new_vchno = vchno , " & "    new_our_vchno = our_vchno "
    gCon.Execute "update payhist " & "set new_vchno = vchno , " & "    new_our_vchno = our_vchno "
    mField_44 = "update jvxref " & "set new_vch_no = vchno , " & "    new_vch_no1 = vchno1, " & _
        "    new_vch_no2 = vchno2"
    gCon.Execute "update jvxref " & "set new_vch_no = vchno , " & "    new_vch_no1 = vchno1, " & _
        "    new_vch_no2 = vchno2"
    mField_44 = "select * from control " & "where prog_name = 'USER-SER' "
    Set rs_48 = New ADODB.Recordset
    rs_48.Open "select * from control " & "where prog_name = 'USER-SER' ", gCon, adOpenDynamic, adLockOptimistic
    If Not (rs_48.RecordCount) Then
        rs_48.AddNew
        rs_48!prog_name = "USER-SER"
    End If
    rs_48!Series = Left(dtp_300.Value, 1)
    rs_48.Update
    mField_44 = "update trantype set no_1 = 0"
    gCon.Execute "update trantype set no_1 = 0"
    mField_44 = "delete from trantypeser"
    gCon.Execute "delete from trantypeser"
    mField_44 = "select a.* from inf a, trantype b " & "where a.tran_type <> '98' " & "  and a.bt = b.bt " & _
        "  and a.tran_type = b.tran_type " & "  and b.print_sel = 'R' " & _
        "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.id_no"
    Call OpenRecordset(0, "select a.* from inf a, trantype b " & "where a.tran_type <> '98' " & _
        "  and a.bt = b.bt " & "  and a.tran_type = b.tran_type " & "  and b.print_sel = 'R' " & _
        "order by a.bt,a.tran_type,format(a.vchdate,'yyyymmdd'),a.id_no")
    Do
        txt_tran_type.Text = Format(vVar_1c, "00000000") & "  -  " & mRs!bt & "  -  " & mRs!tran_type & _
            "  -  " & Format(mRs!vchdate, "dd-mm-yyyy")
        mField_44 = "select * from trantype " & "where bt = '" & mRs!bt & "' " & "  and tran_type = '" & _
            mRs!tran_type & "' "
        Call OpenRecordset(0, "select * from trantype " & "where bt = '" & mRs!bt & "' " & _
            "  and tran_type = '" & mRs!tran_type & "' ")
        If Not (rsTemp.RecordCount) Then
            rsTemp.AddNew
            rsTemp!bt = mRs!bt
            rsTemp!tran_type = mRs!tran_type
            rsTemp.Update
        End If
        sVar_270 = gVar_18931dc
        If gVar_18931dc = "Y" Then
            mField_48 = Trim(Format((rsTemp!no_1 + 1), "#########0"))
            mField_48 = Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))
            mField_48 = Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
                Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))
        End If
        If gVar_18931dc = 0x4f0e7c Then
            mField_44 = "select * from trantypeser " & "where bt = '" & _
                Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
                Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!bt & "' " & "  and tran_type = '" & _
                Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
                Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!tran_type & "' " & _
                "  and ser_val = '" & Format(mRs!vchdate, "yyyymm") & "'"
            Call OpenRecordset(0, "select * from trantypeser " & "where bt = '" & _
                Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
                Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!bt & "' " & "  and tran_type = '" & _
                Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
                Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))))!tran_type & "' " & _
                "  and ser_val = '" & Format(mRs!vchdate, "yyyymm") & "'")
            If Not (rsTemp.RecordCount) Then
                rsTemp.AddNew
                rsTemp!bt = rsTemp!bt
                rsTemp!tran_type = mRsAux!tran_type
                rsTemp!ser_val = Format(mRs!vchdate, "yyyymm")
                rsTemp!no_1 = 0
                rsTemp.Update
            End If
        Else
            If gVar_18931dc = "C" Then
                mField_44 = "select * from trantypeser " & "where bt = '" & rsTemp!bt & "' " & _
                    "  and tran_type = '" & rsTemp!tran_type & "' " & "  and ser_val = '" & _
                    Format(mRs!vchdate, "yymmdd") & "'"
                Call OpenRecordset(0, "select * from trantypeser " & "where bt = '" & rsTemp!bt & "' " & _
                    "  and tran_type = '" & rsTemp!tran_type & "' " & "  and ser_val = '" & _
                    Format(mRs!vchdate, "yymmdd") & "'")
                If Not (rsTemp.RecordCount) Then
                    rsTemp.AddNew
                    rsTemp!bt = rsTemp!bt
                    rsTemp!tran_type = mRsAux!tran_type
                    rsTemp!ser_val = Format(mRs!vchdate, "yymmdd")
                    rsTemp!no_1 = 0
                    rsTemp.Update
                End If
                Me = rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000"))
            End If
        End If
        sVar_24 = 0x51b9d8
        sVar_24 = "effline"
        sVar_24 = "infrem"
        sVar_24 = "excpla"
        sVar_24 = "billhist"
        mField_44 = "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & _
            "' " & "  and tran_type = '" & rsTemp!ser_val & "' " & "  and vchno = '" & mRs!vchdate & "'"
        Me = "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & _
            "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & _
            "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & _
            "' " & "  and tran_type = '" & rsTemp!ser_val & "'"
        mField_44 = "update payhist set new_Our_vchno = '" & "update payhist set new_vchno = '" & _
            rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & _
            Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & _
            "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "'" & "        id_no = '" & "' " & _
            "where bt = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & _
            Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and our_tran_type = '" & mRs!vchdate & _
            "' " & "  and our_vchno = '" & "select * from trantypeser " & "where bt = '" & rsTemp!bt & "' " & _
            "  and tran_type = '" & rsTemp!tran_type & "' " & "  and ser_val = '" & _
            Format(mRs!vchdate, "yymmdd") & "'" & "'"
        sVar_24 = 0x51bb24
        sVar_24 = 0x51bb30
        sVar_24 = "pthl"
        sVar_24 = "pthl1"
        sVar_24 = "ptlL"
        sVar_24 = "ptlR"
        mField_44 = "update itemtrn set new_vch_no = '" & "update payhist set new_vchno = '" & _
            rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & _
            Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & _
            "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "' " & "where bt = '" & "' " & _
            "  and tran_type = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & _
            Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and doc_no = '" & mRs!vchdate & "'"
        mField_44 = "update jvxref " & "set new_vch_no = '" & "update payhist set new_vchno = '" & _
            rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & _
            Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & _
            "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "'" & "    new_vch_no1 = '" & _
            Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt1 = '" & "' " & _
            "  and vchno1 = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & _
            Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and tran_type1 = '" & mRs!vchdate & _
            "' "
        mField_44 = "update jvxref " & "set new_vch_no2 = '" & "update payhist set new_vchno = '" & _
            rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & _
            Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & _
            "' " & "  and tran_type = '" & rsTemp!ser_val & "'" & "' " & "where bt2 = '" & "' " & _
            "  and vchno2 = '" & "update payhist set new_vchno = '" & rsTemp!ser_val & _
            Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & _
            "  and tran_type = '98' " & "  and vchno = '" & "' " & "  and tran_type2 = '" & mRs!vchdate & _
            "' "
        sVar_24 = 0x51bccc
        If gVar_18931dc = "Y" Then
            If Not ("update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & "' " & "  and tran_type = '" & rsTemp!ser_val & "'") Then
                mRsCheck!no_1 = Val(Mid(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
                    Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))), 7, 4))
                mRsCheck.Update
            End If
        End If
        "update payhist set new_vchno = '" & rsTemp!ser_val & Trim(Format((rsTemp!no_1 + 1), "0000")) & "' " & _
            "where bt2 = '" & "' " & "  and tran_type = '98' " & "  and vchno = '" & _
            "update payhist set new_vchno = '" & Trim(Trim(Format((rsTemp!no_1 + 1), "#########0"))) & _
            Trim(Trim(Trim(Format((rsTemp!no_1 + 1), "#########0")))) & "' " & "where bt2 = '" & rsTemp!no_1 & _
            "' " & "  and tran_type = '" & rsTemp!ser_val & "'".MoveNext
    Loop
    mField_44 = "update itemtrn set doc_no = new_vch_no "
    gCon.Execute "update itemtrn set doc_no = new_vch_no "
    mField_44 = "update payhist set vchno = new_vchno, our_vchno = new_our_vchno "
    gCon.Execute "update payhist set vchno = new_vchno, our_vchno = new_our_vchno "
    mField_44 = "update jvxref " & "set vchno = new_vch_no, " & "    vchno1 = new_vch_no1, " & _
        "    vchno2 = new_vch_no2"
    gCon.Execute "update jvxref " & "set vchno = new_vch_no, " & "    vchno1 = new_vch_no1, " & _
        "    vchno2 = new_vch_no2"
    gCon.CommitTrans
    MsgBox "Process Done.", 64, "Message"
End Sub

Private Sub QueryData_a09c90(ByRef pArg1 As Variant)
    Me = "update " & pArg1 & " set vchno = '" & mField_48 & "' " & "where bt = '" & mRs!bt & "' " & _
        "  and id_no = '" & mRs!id_no & "' "
    gCon.Execute "update " & pArg1 & " set vchno = '" & mField_48 & "' " & "where bt = '" & mRs!bt & "' " & _
        "  and id_no = '" & mRs!id_no & "' "
    Me = "update " & pArg1 & " set vchno = '" & mField_48 & "' " & "where bt = '" & mRs!bt & "' " & _
        "  and id_no = '9" & Mid(mRs!id_no, 2, 9) & "' "
    gCon.Execute "update " & pArg1 & " set vchno = '" & mField_48 & "' " & "where bt = '" & mRs!bt & "' " & _
        "  and id_no = '9" & Mid(mRs!id_no, 2, 9) & "' "
End Sub

Private Sub QueryData_a0a450()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_fc As String
    Call Proc_00703b80()
    sVar_fc = gVar_18931dc
    If gVar_18931dc = "Y" Then
    Else
        If gVar_18931dc = 0x4f0e7c Then
            If dtp_300 < 0 Then
                If gVar_18931dc = "C" Then
                    dtp_300.Value = "M - Monthly"
                End If
            End If
        End If
    End If
    mField_44 = "Select * from trantype order by bt,name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from trantype order by bt,name", gCon, adOpenDynamic, adLockOptimistic
    ctl_310.WindowTitle = 1
    ctl_310.Value = "ALL BOOK"
    ctl_310.WindowTitle = 1
    Do
        If rs_20!bt <> "" Then
            ctl_310.WindowTitle = ctl_310.WindowTitle
            ctl_310.Value = rs_20!bt
            If "SL" = rs_20!bt Then
                ctl_310.Value = "SALES"
            End If
            If "PU" = rs_20!bt Then
                ctl_310.Value = "PURCHASE"
            End If
            If "RE" = rs_20!bt Then
                ctl_310.Value = "RECEIPT"
            End If
            If "PA" = rs_20!bt Then
                ctl_310.Value = "PAYMENT"
            End If
            If "JV" = rs_20!bt Then
                ctl_310.Value = "JOURNAL VOUCHER"
            End If
            If "DN" = rs_20!bt Then
                ctl_310.Value = "CREDIT NOTE"
            End If
            If "CN" = rs_20!bt Then
                ctl_310.Value = "DEBIT NOTE"
            End If
            If 0x4f66c0 = rs_20!bt Then
                ctl_310.Value = "CASH/BANK"
            End If
            ctl_310.WindowTitle = ctl_310.WindowTitle
            ctl_310.Value = rs_20!bt
            ctl_310.Value = ("     " + rs_20!Name)
        Else
            ctl_310.WindowTitle = ctl_310.Value
            ctl_310.Value = rs_20!bt
            ctl_310.Value = ("     " + rs_20!Name)
        End If
        ctl_310.Value = rs_20!tran_type
        rs_20.MoveNext
    Loop
    ctl_310.Value = 0
    ctl_310.Value = 3525
    ctl_310.Value = 0
End Sub

Private Sub Proc_00a0c830()
    If ctl_310.Value <> 0 Then
        If ctl_310.Value <> "" Then
            Do
                If Me <= Me Then
                    ctl_310.Value = "Y"
                    mField_4e = ctl_310
                End If
            Loop
            Do
                ctl_310.Value = ""
                mField_4e = ctl_310
            Loop
            If ctl_310.Value <> "" Then
                If ctl_310.Value <> "" Then
                    mField_4e = 1
                    Do
                        If ctl_310 <= ctl_310 Then
                            ctl_310.Value = "Y"
                            mField_4e = 1
                        End If
                    Loop
                    mField_4e = 1
                    Do
                        ctl_310.Value = ""
                        mField_4e = 1
                    Loop
                    ctl_310.Value = "Y"
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00a0d740(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If Me = 32 Then
    Else
        If pArg2 = 1 Then
            Do
                If Me <= Me Then
                    ctl_310.Value = ""
                    mField_4e = ctl_310
                End If
            Loop
            If ctl_310 = 115 Then
                Do
                    If ctl_310 <= ctl_310 Then
                        ctl_310.Value = "Y"
                        mField_4e = ctl_310
                    End If
                Loop
            End If
        End If
    End If
End Sub
