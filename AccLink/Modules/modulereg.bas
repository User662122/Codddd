Attribute VB_Name = "modulereg"
Option Explicit

' =============================================================================
' Module/Object : modulereg (Modules/modulereg.bas)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 15)
' =============================================================================

Public Sub Proc_009898b0()
    Dim sVar_20 As String
    sVar_20 = "'"
    Call Proc_007171b0()
End Sub

Public Sub Proc_0098d650()
    gCon.Execute "delete from ldr1"
End Sub

Public Sub Proc_0098e6e0()
    gCon.Execute "delete from ldr1"
End Sub

Public Sub Proc_00992650(ByRef pArg1 As Variant)
    Dim rs_28 As ADODB.Recordset
    Dim rs_2c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim sSql_34 As String
    Call OpenRecordset(rs_28, "Select * from accmst " & _
        "where acc_code not in (select parent_code from accbom) " & "  and acc_type between '03' and '04' " & _
        "  and sys_flag <> 'Y' " & "order by name")
    sSql_34 = "select * from ldr1 order by acc_code"
    Call OpenRecordset(rs_2c, "select * from ldr1 order by acc_code")
    Do
        rs_28.Find "Name = '" & pArg1.Value & "'"
        If Not rs_28.EOF Then
            rs_2c.AddNew
            rs_2c!acc_code = rs_28!acc_code
            rs_2c.Update
        End If
    Loop
    MsgBox "No Data Selected For Report", 64, "Message"
    Call Proc_00993de0()
    sSqlQuery = "delete from ldr1"
End Sub
