VERSION 5.00
Begin VB.Form frmPAE
   Caption         =   "frmPAE"
   Begin VB.ComboBox cbo_300
   End
   Begin VB.ComboBox cbo_308
   End
   Begin VB.ComboBox cbo_no_1
   End
   Begin VB.TextBox txt_cl_st
   End
End
Attribute VB_Name = "frmPAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPAE (Forms/Transactions_Sales_Purchase_Orders/frmPAE.frm)
' SQL/ADO Procs : 13 (Total Procedures in Binary: 19)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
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
Private mField_6a As Variant
Private mField_6c As Variant
Private mField_78 As Variant
Private mField_84 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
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

Private Sub Proc_016ea6e0()
    If Not ("" = Trim(ctl_34c.Value)) Then
        If mField_5c = "INQ." Then
        Else
            mRsAux.MoveFirst
            MsgBox "Item Not Found In Master", 64, "Message"
            txt_cl_st.Text = Format(ctl_34c!cl_st, "######0.000")
        End If
    End If
End Sub

Private Sub Proc_016eac60()
    mRsTemp.MoveFirst
    MsgBox "Invalid Transaction Type", 64, "Message"
End Sub

Private Sub AddRecord_16eb080()
    Call Proc_00703b80()
    mField_58 = "INV"
    mField_54 = "select * from control " & "where prog_name = '" & "INV" & "'"
    Call OpenRecordset(mField_48, "select * from control " & "where prog_name = '" & "INV" & "'")
    If Not (mField_48.RecordCount) Then
        mField_48.AddNew
        mField_48!prog_name = "INV"
        mField_48.Update
        mField_48.Requery
    End If
    mField_54 = "select * from trantype " & "where bt = '" & "INV" & "'"
    Call OpenRecordset(mRsTemp, "select * from trantype " & "where bt = '" & "INV" & "'")
    If Not (mRsTemp.RecordCount) Then
        MsgBox "Please Add Tran Type In Master", 64, "Message"
    End If
    mField_54 = "select * from item " & "where isnull(status) or status = 1 " & "order by name"
    Call OpenRecordsetCon(mRsAux, "select * from item " & "where isnull(status) or status = 1 " & _
        "order by name", gCon)
    ctl_34c.ReportFileName = "Itemcode"
    mField_54 = "select * from pth " & "where bt = '" & "INV" & "' " & "order by tran_type,vchno"
    Call OpenRecordsetCon(mField_4c, "select * from pth " & "where bt = '" & "INV" & "' " & _
        "order by tran_type,vchno", gCon)
    mField_5c = "INQ."
    Call Proc_00705630()
End Sub

Private Sub Proc_016eba40()
    Dim sVar_14 As String
    sVar_14 = "00011000001"
    Call Proc_00706fc0()
    Call Proc_00705d30()
    mField_5c = 0x4f52a8
    Call Proc_00705630()
    cbo_308.Text = GetSeries()
End Sub

Private Sub Proc_016ebcc0()
    Dim sVar_14 As String
    If mField_5c <> "INQ." Then
        sVar_14 = "11100111111"
        Call Proc_00706fc0()
        mField_5c = "INQ."
        Call Proc_00705630()
        mField_68 = 65535
        Call Proc_0070dd40(ctl_338, 0)
    End If
End Sub

Private Sub Proc_016ebe50()
    Dim sVar_14 As String
    If "" = Trim(cbo_no_1) Then
        MsgBox "Please Select Voucher No From FIND", 64, "Message"
    Else
        sVar_14 = "00011000001"
        Call Proc_00706fc0()
        mField_5c = "Edit"
        Call Proc_00705630()
        gCon.BeginTrans
    End If
End Sub

Private Sub AddRecord_16ec3d0()
    Dim sVar_1d8 As String
    sVar_1d8 = gVar_18931dc
    If gVar_18931dc = "Y" Then
        cbo_no_1.Text = Trim(Format((mRsTemp!no_1 + 1), "#########0"))
        cbo_no_1.Text = Trim(cbo_no_1)
        cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
    End If
    mField_54 = "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & "  and tran_type = '" & _
        cbo_no_1!tran_type & "' " & "  and ser_val = '" & Format(ctl_31c.Text, "yyyymm") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & cbo_no_1 & "' " & _
        "  and tran_type = '" & cbo_no_1!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_31c.Text, "yyyymm") & "'", gCon)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_31c.Text, "yyyymm")
        mField_44!no_1 = 0
        mField_44.Update
    End If
    mField_54 = "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_31c.Text, "yymmdd") & "'"
    Call OpenRecordsetCon(mField_44, "select * from trantypeser " & "where bt = '" & mField_44!no_1 & "' " & _
        "  and tran_type = '" & mField_44!tran_type & "' " & "  and ser_val = '" & _
        Format(ctl_31c.Text, "yymmdd") & "'", gCon)
    If Not (mField_44.RecordCount) Then
        mField_44.AddNew
        mField_44!bt = mRsTemp!bt
        mField_44!tran_type = mRsTemp!tran_type
        mField_44!ser_val = Format(ctl_31c.Text, "yymmdd")
        mField_44!no_1 = 0
        mField_44.Update
    End If
End Sub

Private Sub QueryData_16ee170()
    Dim rs_38 As ADODB.Recordset
    If Not ("" = Trim(cbo_no_1)) Then
        cbo_no_1.Text = UCase(cbo_no_1)
        If mField_5c = 0x4f52a8 Then
            cbo_no_1.Text = Trim(cbo_no_1)
            If Len(cbo_no_1.Text) <> 9 Then
                cbo_no_1.Text = Trim(cbo_no_1)
                cbo_no_1.Text = cbo_no_1 & Trim(cbo_no_1)
            End If
        End If
        mRsTemp.Find "name = '" & ctl_348.Value & "'"
        mField_54 = "Select * from pth " & "where bt = '" & mField_58 & "' " & "  and vchno = '" & _
            cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & "' "
        Set rs_38 = New ADODB.Recordset
        rs_38.Open "Select * from pth " & "where bt = '" & mField_58 & "' " & "  and vchno = '" & _
            cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
            "' ", gCon, adOpenDynamic, adLockOptimistic
        If Not (rs_38.RecordCount) Then
            mField_6c = 65535
            Call Proc_0070dd40(ctl_338, 0)
        End If
    End If
End Sub

Private Sub SaveRecord_16eeac0()
    Dim rs_58 As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_38 As String
    Dim vVar_b0 As Variant
    Call Proc_00706340()
    MsgBox "A/c Period : " & Format(gSeries, "dd/mm/yyyy") & " To " & Format(vVar_b0, "dd/mm/yyyy"), 64, "Message"
    If gVar_1893240 <> 10 Then
        MsgBox "Do You Want To Save Current Entry ?", 36, "Save Entry"
    End If
    If "" = Trim(cbo_no_1) <> 10 Then
        MsgBox "Voucher No. Required", 64, "Message"
        cbo_no_1.AddItem 0x16f08c3
        Do
            Do
                If Len(cbo_no_1.Text) <> 8 Then
                    If Len(cbo_no_1.Text) <> 8 Then
                        MsgBox "Voucher No. Not Valid", 64, "Message"
                        cbo_no_1.AddItem -1
                    Else
                        If "" = Trim(ctl_348.Value) <> 10 Then
                            MsgBox ctl_348.Value, 64, ctl_348.Value
                        Else
                            sVar_24 = mField_5c
                            If mField_5c = 0x4f52a8 Then
                                mField_54 = "Select * from pth " & "where bt = '" & mField_58 & "' " & _
                                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & _
                                    mRsTemp!tran_type & "' " & "order by bt,tran_type,vchno"
                                Set rs_58 = New ADODB.Recordset
                                rs_58.Open "Select * from pth " & "where bt = '" & mField_58 & "' " & _
                                    "  and vchno = '" & cbo_no_1.Text & "' " & "  and tran_type = '" & _
                                    mRsTemp!tran_type & "' " & _
                                    "order by bt,tran_type,vchno", gCon, adOpenDynamic, adLockOptimistic
                                If rs_58.RecordCount > 10 Then
                                    MsgBox "Voucher No Already Exist" & mRsTemp!tran_type & _
                                        "Please Submit Another Voucher No ", 64, "Select * from pth " & _
                                        "where bt = '" & mField_58 & "' " & "  and vchno = '" & _
                                        cbo_no_1.Text & "' " & "  and tran_type = '" & mRsTemp!tran_type & _
                                        "' "
                                End If
                            End If
                        End If
                    End If
                End If
            Loop
        Loop
    End If
    gCon.BeginTrans
    mField_54 = mRsTemp!tran_type
    mField_48.Find "Prog_name = '" & mRsTemp!tran_type & "'"
    mField_48!no_1 = Val(cbo_308.Text)
    mField_48.Update
    mField_54 = "tran_type = '" & mRsTemp!tran_type & "'"
    mRsTemp.Requery
    mRsTemp.Find "tran_type = '" & mRsTemp!tran_type & "'"
    If gVar_18931dc = "Y" Then
        mRsTemp!no_1 = Val(cbo_no_1.Text)
    Else
        mField_44!no_1 = Val(Mid(cbo_no_1, 7, 4))
        mField_44.Update
    End If
    If mField_5c = "Edit" Then
        gCon.BeginTrans
    End If
    sVar_38 = "11100111111"
    Call Proc_00706fc0()
    gCon.CommitTrans
    mField_5c = "INQ."
    Call Proc_00705630()
    Call Proc_0070dd40(ctl_338, 10)
End Sub

Private Sub Proc_016f08e0()
    Dim rs_88 As ADODB.Recordset
    Dim vVar_a0 As Variant
    mField_54 = "Select * from ptl " & "where bt = '" & mField_58 & "' " & "  and vchno = '" & "' " & _
        "  and tran_type = '" & vVar_a0 & "' " & "order by bt,tran_type,vchno"
    Set rs_88 = New ADODB.Recordset
    mField_54 = "Select * from itemtrn " & "where bt = '" & mField_58 & "' " & "  and doc_no = '" & "' " & _
        "  and tran_type = '" & vVar_a0 & "' " & "order by bt,tran_type,doc_no"
    Set rs_88 = New ADODB.Recordset
    MsgBox "Invalid Transaction Type Data Not Saves", 64, "Message"
End Sub

Private Sub Proc_016f6300()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_28 As String
    Dim vVar_b4 As Variant
    Dim vVar_f4 As Variant
    Call Proc_00705d30()
    sVar_28 = "10000000001"
    Call Proc_00706fc0()
    Do
        Call Proc_00707b50()
    Loop
    mField_5c = "INQ."
    mField_54 = "select * from ptl " & "where bt = '" & ctl_318 & "' " & "  and tran_type = '" & vVar_b4 & _
        "' " & "  and vchno = '" & vVar_f4 & "' "
    Set rs_40 = New ADODB.Recordset
    Call Proc_00707b50()
    MsgBox "Transection Type Not Define...", 64, "Message"
    mField_5c = "INQ."
    64 = "INQ."
End Sub

Private Sub DeleteRecord_16f86a0()
    Dim vVar_48 As Variant
    Dim vVar_98 As Variant
    mField_54 = "delete from ItemTrn " & "where bt = '" & mField_58 & "' " & "  and doc_no = '" & vVar_48 & _
        "' " & "  and tran_type = '" & vVar_98 & "' "
    mField_54 = "select * from ItemTrn " & "where bt = '" & mField_58 & "' " & "  and doc_no = '" & "' " & _
        "  and tran_type = '" & vVar_98 & "' " & "order by doc_no,tran_type"
    Call OpenRecordsetCon(mRsCheck, "select * from ItemTrn " & "where bt = '" & mField_58 & "' " & _
        "  and doc_no = '" & "' " & "  and tran_type = '" & vVar_98 & "' " & _
        "order by doc_no,tran_type", gCon)
End Sub

Private Sub QueryData_16fa9e0()
    Dim sSqlQuery As String
    Dim sVar_1e8 As String
    Dim vVar_120 As Variant
    Dim vVar_70 As Variant
    Dim vVar_a0 As Variant
    If Not ("" = Trim(cbo_no_1)) Then
        MsgBox "Do You Want To Delete Current Record " & cbo_no_1 & vVar_70 & "Voucher No. :  " & _
            vVar_a0, 36, "Confirmation"
        If MsgBox "Do You Want To Delete Current Record " & cbo_no_1 & vVar_70 & "Voucher No. :  " & vVar_a0, 36, "Confirmation" = 7 Then
            sVar_1e8 = gVar_18931dc
            If gVar_18931dc = "Y" Then
                If cbo_no_1 = Val(0) Then
                    If gVar_18931dc = 0x4f0e7c Then
                        mField_54 = vVar_120
                        Call OpenRecordsetCon(mField_44, vVar_120, gCon)
                        If vVar_70 = Val(Right(cbo_no_1, 4)) Then
                            mField_54 = vVar_120
                            Call OpenRecordsetCon(mField_44, vVar_120, gCon)
                        End If
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "select * from trantypeser "
    sSqlQuery = "where bt = '"
End Sub
