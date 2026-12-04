VERSION 5.00
Begin VB.Form frmStkTransfer
   Caption         =   "frmStkTransfer"
End
Attribute VB_Name = "frmStkTransfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmStkTransfer (Forms/Transactions_Textile_Mill_JobWork/frmStkTransfer.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 1)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_48 As Variant
Private mField_54 As Variant
Private mField_68 As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_16fc1c0()
    Dim rs_4c As ADODB.Recordset
    Dim sVar_28 As String
    Dim sVar_34 As String
    Dim vVar_100 As Variant
    sVar_34 = "D:\SOURCE\BORSARA\HTEPL\DBF\06-BHAVNA DEVENDRA BACHKANIWALA\2223"
    sVar_28 = "D:\SOURCE\BORSARA\HTEPL\DBF\06-BHAVNA DEVENDRA BACHKANIWALA\2324"
    Call OpenConnection()
    mField_48 = "select * from item"
    Call OpenRecordsetCon(mRs, "select * from item", gConMain)
    Call OpenRecordsetCon(mRsAux, "select * from item", gConTarget)
    MsgBox "Do You Want To Re-Create OP STOCK IN IMM ?", 36, "Confirmation"
    MsgBox "Do You Want To Re-Create OP STOCK IN IMMTRN ?", 36, "Confirmation"
    mField_48 = "delete from itemtrn " & "where bt = 'PU' " & "  and mid(doc_no,1,2) = 'O-' "
    mField_48 = "select * from item"
    Call OpenRecordsetCon(mRsAux, "select * from item", gConTarget)
    Do
        If 0x56fa24 = "" Then
            MsgBox "0", 0
        End If
        mField_48 = "select * from itemtrn " & "where itemcode = " & "0" & " " & "  and bt = 'PU' " & _
            "order by tran_date desc"
        Call OpenRecordsetCon(mRsCheck, "select * from itemtrn " & "where itemcode = " & "0" & " " & _
            "  and bt = 'PU' " & "order by tran_date desc", gConMain)
        mField_48 = "select * from itemtrn " & "where itemcode = " & "0" & " " & "order by tran_date"
        Call OpenRecordsetCon(mRsTemp, "select * from itemtrn " & "where itemcode = " & "0" & " " & _
            "order by tran_date", gConTarget)
        Do
            mField_48 = "select b.*, a.refno,a.refdate " & "from ptl b, pth a " & "where a.bt = b.bt " & _
                "  and a.tran_type = b.tran_type " & "  and a.id_no = b.id_no " & "  and b.itemcode = " & _
                "0" & " " & "  and b.bt = '" & "select * from itemtrn " & "where itemcode = " & "0" & " " & _
                "  and bt = 'PU' " & "order by tran_date desc" & "'" & "  and b.id_no = '" & vVar_100 & "'"
            Set rs_4c = New ADODB.Recordset
        Loop
    Loop
End Sub
