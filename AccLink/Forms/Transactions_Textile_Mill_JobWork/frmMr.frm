VERSION 5.00
Begin VB.Form frmMr
   Caption         =   "frmMr"
   Begin VB.ComboBox cbo_300
   End
   Begin MSComCtl2.DTPicker dtp_304
   End
   Begin VB.Label lbl_314
   End
   Begin VB.TextBox txt_rowitem
   End
End
Attribute VB_Name = "frmMr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMr (Forms/Transactions_Textile_Mill_JobWork/frmMr.frm)
' SQL/ADO Procs : 9 (Total Procedures in Binary: 18)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_1a4 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_4e As Variant
Private mField_52 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00c42560()
    ctl_318.WindowTitle = 0
End Sub

Private Sub Proc_00c426a0()
    ctl_31c.WindowTitle = 1
End Sub

Private Sub DeleteRecord_c428e0()
    Dim vVar_38 As Variant
    If Not ("" = Trim(txt_rowitem.Value)) Then
        mField_48 = "delete from mr where itemcode = " & txt_rowitem.Value
        gCon.Execute "delete from mr where itemcode = " & txt_rowitem.Value
        mRs.Requery
        Do
            If 1 <= vVar_38 Then
                If Not (mRs.RecordCount) Then
                    mRs.MoveFirst
                    mRs.Find "rowitem = " & CStr(Val(ctl_31c.Value))
                End If
                If mRs.EOF Then
                    mRs.AddNew
                End If
                mRs!itemcode = txt_rowitem.Value
                mRs!rowitem = ctl_31c.Value
                mRs!flag = Left(ctl_31c.Value, 1)
                mRs!req_qnty = ctl_31c.Value
                mRs.Update
            End If
        Loop
    End If
    ctl_31c.WindowTitle = 1
    mField_48 = "delete from mr_cost where itemcode = " & txt_rowitem.Value
    gCon.Execute "delete from mr_cost where itemcode = " & txt_rowitem.Value
    mRsAux.Requery
    Do
        If Not (mRsAux.RecordCount) Then
            mRsAux.MoveFirst
            mRsAux.Find "remcode = " & CStr(Val(ctl_328.Value))
        End If
        If mRsAux.EOF Then
            mRsAux.AddNew
        End If
        mRsAux!itemcode = txt_rowitem.Value
        mRsAux!remcode = ctl_328.Value
        mRsAux!amount = Val(ctl_328.Value)
        mRsAux.Update
    Loop
    ctl_31c.WindowTitle = 1
End Sub

Private Sub PrintReport_c43d90()
    Call Proc_00703b80()
    mField_48 = "select * from item order by name"
    Call OpenRecordset(mRsCheck, "select * from item order by name")
    txt_rowitem.ReportFileName = "Itemcode"
    mField_48 = "select * from item order by name"
    Call OpenRecordset(mRsTemp, "select * from item order by name")
    ctl_320.ReportFileName = "Itemcode"
End Sub

Private Sub QueryData_c44110()
    ctl_31c.WindowTitle = 1
    ctl_31c.Value = "Row Item"
    ctl_31c.Value = "Type"
    ctl_31c.Value = "Per/Qty"
    ctl_31c.Value = "Item Code"
    ctl_31c.Value = 3570
    ctl_31c.Value = 1460
    ctl_31c.Value = 1000
    ctl_31c.Value = 0
    ctl_328.WindowTitle = 0
    Me = "select * from remmst " & " where bt = 'MC' " & "  and tran_type = '00' " & "order by remcode"
    Call OpenRecordsetCon(mField_44, "select * from remmst " & " where bt = 'MC' " & _
        "  and tran_type = '00' " & "order by remcode", gCon)
    Do
        If Not mField_44.EOF Then
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = mField_44!remcode
            ctl_328.Value = mField_44!ShortName
            If IsNull(mField_44!texttype) Then
                If Not ("" = Trim(mField_44!texttype)) Then
                    ctl_328.Value = mField_44!texttype
                End If
                ctl_328.Value = 0x4f05d0
            End If
            ctl_328.Value = 315
            mField_44.MoveNext
        End If
    Loop
    ctl_328.Value = 0
    ctl_328.Value = 3500
    ctl_328.Value = 1500
    ctl_328.Value = 0
End Sub

Private Sub QueryData_c45250()
    If Not ("" = Trim(txt_rowitem.Value)) Then
        mRsCheck.MoveFirst
        mRsCheck.Find "name = '" & txt_rowitem.Value & "'"
        If mRsCheck.EOF Then
            MsgBox "Invalid Item", 64, "Message"
        Else
        End If
        MsgBox "Finish And Row Item Can Not Be Same", 64, "Message"
    Else
        mField_48 = "select * from mr where itemcode = " & txt_rowitem.Value
        Call OpenRecordset(mRs, "select * from mr where itemcode = " & txt_rowitem.Value)
        ctl_31c.WindowTitle = 1
        Do
            If Not mRs.EOF Then
                mRsTemp.MoveFirst
                mRsTemp.Find "itemcode = " & mRs!rowitem
                If Not mRsTemp.EOF Then
                    ctl_31c.WindowTitle = 0
                    ctl_31c.Value = mRsTemp!Name
                    ctl_31c.Value = "O = Other"
                    ctl_31c.Value = Format(mRs!req_qnty, "####0.000")
                    ctl_31c.Value = mRsTemp!itemcode
                End If
                mRs.MoveNext
            End If
        Loop
    End If
    mField_48 = "select * from mr_cost where itemcode = " & txt_rowitem.Value
    Call OpenRecordset(mRsAux, "select * from mr_cost where itemcode = " & txt_rowitem.Value)
    Do
        ctl_328.Value = CStr(0)
    Loop
    Do
        ctl_328.Value = mRsAux!amount
        mRsAux.MoveNext
    Loop
End Sub

Private Sub Proc_00c467e0()
    If Not ("" = Trim(ctl_320.Value)) Then
        mRsTemp.MoveFirst
        mRsTemp.Find "name = '" & ctl_320.Value & "'"
        If mRsTemp.EOF Then
            Do
                MsgBox "Invalid Item", 64, "Message"
            Loop
        End If
        If mField_4e = 0 Then
            dtp_304.Value = 0
        End If
    End If
End Sub

Private Sub Proc_00c47b90()
    If "" = Trim(cbo_300) Then
    Else
        If mField_4e <> 1 Then
            If mField_4e = 1 Then
                ctl_31c.Value = ctl_320.Value
                ctl_31c.Value = dtp_304.Value
                ctl_31c.Value = cbo_300.Text
                ctl_31c.Value = ctl_320.Value
                Do
                    If 39 <= ctl_31c Then
                        ctl_31c.Value = ctl_31c.Value
                    End If
                Loop
            End If
            mField_4c = 1
            ctl_31c.WindowTitle = 1
        Else
            Do
                If ctl_31c.Value <> ctl_320.Value Then
                    ctl_31c.Value = ctl_320.Value
                    ctl_31c.Value = dtp_304.Value
                    ctl_31c.Value = cbo_300.Text
                    ctl_31c.Value = ctl_320.Value
                End If
            Loop
            If -1 = 0 Then
                mField_4c = 1
                ctl_31c.WindowTitle = 1
                ctl_31c.Value = ctl_320.Value
                ctl_31c.Value = dtp_304.Value
                ctl_31c.Value = cbo_300.Text
                ctl_31c.Value = ctl_320.Value
            End If
        End If
        dtp_304.Value = 15
        cbo_300.Text = ""
    Else
    End If
End Sub

Private Sub Proc_00c4a760()
    If mField_52 = 0 Then
        If mField_44.RecordCount <= 0 Then
        Else
            mField_52 = 1
        End If
    End If
End Sub
