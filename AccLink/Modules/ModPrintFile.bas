Attribute VB_Name = "ModPrintFile"
Option Explicit

' =============================================================================
' Module/Object : ModPrintFile (Modules/ModPrintFile.bas)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 6)
' =============================================================================

Private Sub Proc_01034bf0(ByRef pArg1 As Variant, ByRef pArg2 As Variant, ByRef pArg3 As Variant, ByRef pArg4 As Variant, ByRef pArg5 As Variant, ByRef pArg6 As Variant, ByRef pArg7 As Variant)
    Dim sVar_30 As String
    Dim sVar_3c As String
    Dim sVar_48 As String
    Dim sVar_4c As String
    sVar_30 = pArg1
    sVar_48 = pArg2
    sVar_3c = pArg3
    On Error GoTo ErrHandler
    Call Proc_010357b0()
    MsgBox "File " & pArg1 & " does not exists", 64, "Printer Error Information"
    MsgBox "The Printer Name (" & 0.Value & ") wasn't recognized.", 64, "Printer Error Information"
    Call Proc_01035660()
    Call Proc_010355c0()
    If pArg7 = -1 Then
        Call Proc_010355c0()
    End If
    Call Proc_010355c0()
    If "" <> Trim(pArg3) Then
        Call Proc_010355c0()
    Else
    End If
    sVar_4c = vbCrLf
    Call Proc_010355c0()
    Do
        Call Proc_010355c0()
    Loop
    Exit Sub
ErrHandler:
    Call Error_Log("ModPrintFile", "Proc_01034bf0", Err.Number, Err.Description)
End Sub

Private Sub Proc_010357b0(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    sVar_28 = pArg1
    On Error Resume Next
    On Error GoTo ErrHandler
    Exit Sub
ErrHandler:
    Call Error_Log("ModPrintFile", "Proc_010357b0", Err.Number, Err.Description)
End Sub

Private Sub Proc_01035880(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    Dim sVar_1c As String
    Dim sVar_20 As String
    If "" <> 0 Then
        sVar_1c = pArg1
        sVar_20 = pArg1 & vbCrLf & "Error number: " & CStr(0) & vbCrLf & "Error context: " & pArg1 & vbCrLf & _
            "Error number: " & vbCrLf & "Description:  " & pArg1 & vbCrLf & "Error number: "
        sVar_18 = "Error Window"
        MsgBox pArg1 & vbCrLf & "Error number: " & CStr(0) & vbCrLf & "Error context: " & pArg1 & vbCrLf & _
            "Error number: " & vbCrLf & "Description:  " & pArg1 & vbCrLf & _
            "Error number: ", 48, "Error Window"
    End If
End Sub

Private Sub Proc_01035ca0(ByRef pArg1 As Variant)
    pArg1 = "  Witout Op. Bal."
End Sub
