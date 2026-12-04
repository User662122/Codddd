VERSION 5.00
Begin VB.UserControl CompTitle
   Begin VB.CommandButton cmd_3ac
   End
   Begin VB.TextBox txt_3b0
   End
   Begin VB.TextBox txt_3b4
   End
   Begin VB.TextBox txt_3b8
   End
   Begin VB.TextBox txt_3bc
   End
   Begin VB.TextBox txt_3c0
   End
End
Attribute VB_Name = "CompTitle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : CompTitle (UserControls/CompTitle.ctl)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 25)
' =============================================================================

Private mField_10 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_64 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_84 As Variant
Private mField_88 As Variant
Private mField_8c As Variant
Private mField_94 As Variant
Private mField_9c As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_b8 As Variant
Private mField_c8 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRsCheck As ADODB.Recordset

Public Sub getname_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mRsCheck = pArg1
    txt_3bc.Text = pArg1
End Sub

Public Sub Week_No()
    Dim sVar_18 As String
    sVar_18 = mField_b0
End Sub

Public Sub Week_No_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_b0 = pArg1
    txt_3b4.Text = pArg1
End Sub

Public Sub Time_Int()
    Dim sVar_18 As String
    sVar_18 = mField_b4
End Sub

Public Sub Time_Int_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_b4 = pArg1
End Sub

Public Sub getpass_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_4c = pArg1
    txt_3b8.Text = pArg1
End Sub

Private Sub Proc_00700380()
    mField_e0 = "Accurate  Computer "
    txt_3c0.Text = Format(Date, "dd Mmm yyyy")
End Sub

Private Sub Proc_00700740()
    mField_b8 = 0
    mField_c8 = 0
End Sub

Public Sub getbackcolor_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_6c = pArg1
End Sub

Public Sub getforecolor_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_5c = pArg1
End Sub

Public Sub getframebackcolor_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_7c = pArg1
End Sub

Public Sub getframeforecolor_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_8c = pArg1
End Sub

Public Sub getlabelbackcolor()
    Dim sVar_18 As String
    sVar_18 = mField_ac
End Sub

Public Sub getlabelbackcolor_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_ac = pArg1
End Sub

Public Sub getlabelforecolor_Let(ByRef pArg1 As Variant)
    Dim sVar_18 As String
    sVar_18 = pArg1
    mField_9c = pArg1
End Sub

Private Sub Proc_00702d30()
    txt_3b0.Text = txt_3b0
End Sub
