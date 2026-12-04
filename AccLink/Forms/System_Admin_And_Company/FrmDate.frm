VERSION 5.00
Begin VB.Form FrmDate
   Caption         =   "FrmDate"
End
Attribute VB_Name = "FrmDate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmDate (Forms/System_Admin_And_Company/FrmDate.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 7)
' =============================================================================

Private mField_54 As Variant
Private mField_74 As Variant
Private mField_7c As Variant
Private mRs As ADODB.Recordset

Private Sub Proc_0129c3e0(ByRef pArg1 As Variant, ByRef pArg2 As Variant)
    If pArg2 = 2 Then
        ctl_300.Password = Date
    End If
End Sub

Private Sub Proc_0129c520()
    ctl_300.Password = 0x1893220
End Sub

Private Sub QueryData_129c890(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant)
    Dim sSqlQuery As String
    Dim vVar_68 As Variant
    pArg3.Value = vVar_68
    pArg3.WindowTitle = 0
    Call OpenRecordsetCon(pArg2, gSql, pArg6)
    Do
        If Not pArg2.EOF Then
            pArg3.WindowTitle = pArg3.WindowTitle
            pArg3.Value = pArg2!remcode
            pArg3.Value = pArg2!ShortName
            If IsNull(pArg2!texttype) Then
                If Not ("" = Trim(pArg2!texttype)) Then
                    pArg3.Value = pArg2!texttype
                End If
                pArg3.Value = 0x4f05d0
            End If
            pArg3.Value = vVar_68
            pArg3.Value = 315
            pArg2.MoveNext
        End If
    Loop
    pArg3.Value = 0
    pArg3.Value = 1500
    pArg3.Value = 3500
    pArg3.Value = 0
    pArg3.Value = vVar_68
    sSqlQuery = "select * from remmst "
    sSqlQuery = " where bt = '"
    sSqlQuery = "order by remcode"
End Sub

Private Sub QueryData_129d6c0(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant)
    Dim sSqlQuery As String
    Dim vVar_50 As Variant
    Call OpenRecordsetCon(pArg2, gSql, pArg6)
    If 0x511ca0 = vVar_50 Then
        If 1 = vVar_50 Then
            If 0x511cc4 = vVar_50 Then
                If 1 = vVar_50 Then
                    If 0x4fac14 = vVar_50 Then
                        If 1 = vVar_50 Then
                            Do
                                mRs = 65535
                            Loop
                        End If
                    End If
                End If
            End If
        End If
    End If
    sSqlQuery = "select * from remmstP "
    sSqlQuery = " where bt = '"
    sSqlQuery = " order by remcode"
End Sub
