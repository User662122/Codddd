VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AccTextAddOns"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : AccTextAddOns (Classes/AccTextAddOns.cls)
' Property-Page Helper Class for AccText BoxType / DataFormat / BlankDate
' =============================================================================

Private ctl_318 As Object
Private ctl_31c As Object
Private ctl_320 As Object

Public Sub SyncFormatFromBoxType()
    If ctl_31c Is Nothing Or ctl_320 Is Nothing Then Exit Sub
    If Left(CStr(ctl_31c.Value & ""), 1) = "T" Then
        ctl_320.Text = ""
    ElseIf Left(CStr(ctl_31c.Value & ""), 1) = "N" Then
        ctl_320.Text = "######0.00"
        ctl_320.SetFocus
    ElseIf Left(CStr(ctl_31c.Value & ""), 1) = "C" Then
        ctl_320.Text = "dd/mm/yyyy"
    End If
End Sub

Public Sub ValidateDefaultDate()
    If ctl_318 Is Nothing Then Exit Sub
    If Not IsDate(ctl_318.Text) Then
        MsgBox "Invalid Date  (DD-MMM-YYYY)", vbInformation, "Message"
    Else
        ctl_318.Text = UCase(Format(ctl_318.Text, "dd-MMM-yyyy"))
    End If
End Sub
