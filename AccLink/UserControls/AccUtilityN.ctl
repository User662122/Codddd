VERSION 5.00
Begin VB.UserControl AccUtilityN
   ClientHeight    =   540
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8400
   Begin VB.CommandButton cmdComm
      Caption         =   "Add"
      Height          =   375
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   675
   End
   Begin VB.Label lbl_3ac
      Height          =   255
      Left            =   6000
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
   Begin MSComctlLib.ProgressBar prg_3b0
      Height          =   255
      Left            =   7020
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lbl_3b4
      Height          =   255
      Left            =   4920
      TabIndex        =   3
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "AccUtilityN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event Click(Index As Integer)

Private mButtonMask As String
Private mCapEdit As String
Private mCapSave As String
Private mCapFind As String
Private mCapPrev As String
Private mCapLast As String

Public Property Get BackColor() As OLE_COLOR
    BackColor = UserControl.BackColor
End Property

Public Property Let BackColor(ByVal NewVal As OLE_COLOR)
    UserControl.BackColor = NewVal
End Property

Public Property Get ForeColor() As OLE_COLOR
    ForeColor = UserControl.ForeColor
End Property

Public Property Let ForeColor(ByVal NewVal As OLE_COLOR)
    UserControl.ForeColor = NewVal
End Property

Public Property Get Enabled() As Boolean
    Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal NewVal As Boolean)
    UserControl.Enabled = NewVal
End Property

Public Property Get BackStyle() As Integer
    BackStyle = UserControl.BackStyle
End Property

Public Property Let BackStyle(ByVal NewVal As Integer)
    UserControl.BackStyle = NewVal
End Property

Public Property Get BorderStyle() As Integer
    BorderStyle = UserControl.BorderStyle
End Property

Public Property Let BorderStyle(ByVal NewVal As Integer)
    UserControl.BorderStyle = NewVal
End Property

Public Sub Refresh()
    UserControl.Refresh
End Sub

Public Sub EnaDisButton(Optional ByVal pMask As String = "11100111111")
    mButtonMask = pMask
End Sub

Public Sub EnaDisComm(Optional ByVal pMode As Variant = 0)
End Sub

Public Function EnaDisCmdComm(Optional ByVal pMode As Variant = 0) As Boolean
    EnaDisCmdComm = True
End Function

Private Sub UserControl_Initialize()
    mCapEdit = "Edit"
    mCapSave = "Save"
    mCapFind = "Find"
    mCapPrev = "Prev"
    mCapLast = "Last"
End Sub

Private Sub cmdComm_Click(Index As Integer)
    On Error GoTo ErrHandler
    RaiseEvent Click(Index)
    Exit Sub
ErrHandler:
    Call Error_Log("AccUtilityN", "cmdComm_Click", Err.Number, Err.Description)
End Sub
