VERSION 5.00
Begin VB.Form frmstkUpd
   Caption         =   "frmstkUpd"
   Begin VB.TextBox txt_prate
   End
End
Attribute VB_Name = "frmstkUpd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmstkUpd (Forms/System_Admin_And_Company/frmstkUpd.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 3)
' =============================================================================

Private mField_100 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_90 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub SaveRecord_1528530()
    mRsTemp = "select * from ptl"
    Call OpenRecordset(mRsCheck, "select * from ptl")
    Do
        If Not mRsCheck.EOF Then
            mRsTemp = "select * from itemtrn " & "where bt = '" & mRsCheck!bt & "' " & "  and tran_type = '" & _
                mRsCheck!tran_type & "' " & "  and doc_no = '" & mRsCheck!VchNo & "' " & "  and itemcode = " & _
                mRsCheck!itemcode & " "
            Call OpenRecordset(mRs, "select * from itemtrn " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and tran_type = '" & mRsCheck!tran_type & "' " & "  and doc_no = '" & mRsCheck!VchNo & _
                "' " & "  and itemcode = " & mRsCheck!itemcode & " ")
            If Not (mRs.RecordCount) Then
                If mRs.RecordCount = 1 Then
                    mRs!pur_sal_rate = mRsCheck!unit_rate
                    mRs.Update
                End If
            End If
            mRsCheck.MoveNext
        End If
    Loop
End Sub

Private Sub SaveRecord_1528fd0()
    mRsTemp = "select * from ptl where bt = 'PU' order by id_no "
    Call OpenRecordset(mRsCheck, "select * from ptl where bt = 'PU' order by id_no ")
    Do
        If Not mRsCheck.EOF Then
            mRsTemp = "select * from item " & "where itemcode = " & mRsCheck!itemcode
            Call OpenRecordset(mRs, "select * from item " & "where itemcode = " & mRsCheck!itemcode)
            If Not (mRsCheck.RecordCount) Then
                If mRsCheck.RecordCount = 1 Then
                    mRs!prate = mRsCheck!unit_rate
                    mRs.Update
                End If
            End If
            mRsCheck.MoveNext
        End If
    Loop
End Sub

Private Sub SaveRecord_1529520()
    mRsTemp = "select * from pth order by vch_date"
    Call OpenRecordset(mRsCheck, "select * from pth order by vch_date")
    Do
        If Not mRsCheck.EOF Then
            mRsTemp = "select * from itemtrn " & "where bt = '" & mRsCheck!bt & "' " & "  and doc_no = '" & _
                mRsCheck!VchNo & "' " & "  and itemcode = " & mRsCheck!itemcode & " "
            Call OpenRecordset(mRs, "select * from itemtrn " & "where bt = '" & mRsCheck!bt & "' " & _
                "  and doc_no = '" & mRsCheck!VchNo & "' " & "  and itemcode = " & mRsCheck!itemcode & " ")
            If Not (mRs.RecordCount) Then
                If mRs.RecordCount = 1 Then
                    mRs!pur_sal_rate = mRsCheck!unit_rate
                    mRs.Update
                End If
            End If
            mRsCheck.MoveNext
        End If
    Loop
End Sub
