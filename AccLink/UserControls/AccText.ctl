VERSION 5.00
Begin VB.UserControl AccText
   Begin VB.ComboBox cbo_3a8
   End
End
Attribute VB_Name = "AccText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : AccText (UserControls/AccText.ctl)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 59)
' =============================================================================

Private mField_10 As Variant
Private mField_100 As Variant
Private mField_110 As Variant
Private mField_114 As Variant
Private mField_11c As Variant
Private mField_158 As Variant
Private mField_15c As Variant
Private mField_168 As Variant
Private mField_16c As Variant
Private mField_170 As Variant
Private mField_174 As Variant
Private mField_1b8 As Variant
Private mField_1bc As Variant
Private mField_1e0 As Variant
Private mField_1e4 As Variant
Private mField_1e8 As Variant
Private mField_204 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_52 As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_58 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_74 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_90 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub Proc_00f21950()
    If 0 <> "N" Then
        If mRsCheck = 0 Then
            cbo_3a8.Text = Format(cbo_3a8.Text, mField_48)
        End If
    End If
    If 0 <> "C" Then
        If 2 = Len(Trim(cbo_3a8)) Then
            cbo_3a8.Text = Trim(cbo_3a8) & 0x4fbdf8
        End If
        If 5 = Len(Trim(cbo_3a8)) Then
            cbo_3a8.Text = Trim(cbo_3a8) & 0x50a8a4
        End If
    End If
End Sub

Private Sub Proc_00f21f70()
    mRsCheck = 65535
End Sub

Private Sub Proc_00f223a0()
    Dim vVar_15c As Variant
    Dim vVar_a8 As Variant
    Dim vVar_b8 As Variant
    Dim vVar_c8 As Variant
    cbo_3a8.Text = UCase(cbo_3a8.Text)
    If 0 <> "N" Then
        If "" = Trim(cbo_3a8.Text) Then
            cbo_3a8.Text = "N"
        End If
        If IsNumeric(cbo_3a8.Text) Then
            MsgBox "Please Enter Numeric Value Only", 64, "Message"
            cbo_3a8.AddItem vVar_15c
        Else
        End If
        cbo_3a8.Text = Format(cbo_3a8.Text, mField_48)
    Else
    End If
    If 0 <> "C" Then
        If "" <> Trim(cbo_3a8.Text) Then
            MsgBox "Please Enter Date Value Only", 64, "Message"
            cbo_3a8.Text = UCase(Format(cbo_3a8.Text, "Message"))
        Else
            cbo_3a8.Text = 0
        End If
        If gVar_18931c4 <> 0 Then
            If 0x4f9d3c <> Format(cbo_3a8.Text, "Message") Then
                MsgBox cbo_3a8.Text, 64, "Message"
            Else
                If gVar_189322c <> 0 Then
                    If Format(vVar_b8, vVar_c8) <= Format(cbo_3a8.Text, vVar_a8) Then
                        MsgBox cbo_3a8.Text, 64, "Message"
                        cbo_3a8.AddItem vVar_15c
                    Else
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub Proc_00f236f0(ByRef pArg1 As Variant)
    If 0 <> "C" Then
        If pArg1 = 115 Then
            Call Proc_00718200()
        End If
    End If
End Sub

Public Sub ToolTipText_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
End Sub

Private Sub Proc_00f24810()
    mField_54 = 0
    mSql = 0
    mField_4c = 0x4f05d0
    mField_48 = ""
    mRsTemp = 0xc0ffc0
    mField_44 = 0x80000005
    mField_58 = "01-JAN-1900"
End Sub

Private Sub Proc_00f24930()
    mField_4c = 0
    mField_48 = 0
    mField_58 = 0
End Sub

Public Sub Text_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    cbo_3a8.Text = pArg1
End Sub

Public Sub PasswordChar_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
End Sub

Public Sub BoxType()
    Dim sVar_18 As String
    sVar_18 = mField_4c
End Sub

Public Sub BoxType_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_4c = pArg1
    If pArg1 = 0x4f05d0 Then
        mField_48 = ""
    Else
    End If
    If pArg1 = "N" Then
        mField_48 = "##########"
    End If
    If pArg1 = "C" Then
        mField_48 = ""
    End If
End Sub

Public Sub BlankDate()
    Dim sVar_18 As String
    sVar_18 = mField_58
End Sub

Public Sub BlankDate_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_58 = pArg1
End Sub

Public Sub DataFormat()
    Dim sVar_18 As String
    sVar_18 = mField_48
End Sub

Public Sub DataFormat_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    If 0 <> "N" Then
        mField_48 = pArg1
        cbo_3a8.Text = Format(cbo_3a8.Text, pArg1)
    End If
End Sub

Public Sub FocusColor_Let(ByRef pArg1 As Variant)
    mRsTemp = pArg1
End Sub

Public Sub DisableColor_Let(ByRef pArg1 As Variant)
    mField_44 = pArg1
End Sub
