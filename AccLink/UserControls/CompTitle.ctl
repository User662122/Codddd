VERSION 5.00
Begin VB.UserControl CompTitle
   ClientHeight    =   615
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9000
   Begin VB.CommandButton cmd_3ac
      Caption         =   "X"
      Height          =   315
      Left            =   8520
      TabIndex        =   0
      Top             =   120
      Width           =   375
   End
   Begin VB.TextBox txt_3b0
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1500
   End
   Begin VB.TextBox txt_3b4
      Height          =   285
      Left            =   1680
      TabIndex        =   2
      Top             =   120
      Width           =   900
   End
   Begin VB.TextBox txt_3b8
      Height          =   285
      Left            =   2640
      TabIndex        =   3
      Top             =   120
      Width           =   1500
   End
   Begin VB.TextBox txt_3bc
      Height          =   285
      Left            =   4200
      TabIndex        =   4
      Top             =   120
      Width           =   2800
   End
   Begin VB.TextBox txt_3c0
      Height          =   285
      Left            =   7080
      TabIndex        =   5
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "CompTitle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mCompName As String
Private mUserPass As String
Private mWeekNo As String
Private mTimeInt As Variant
Private mBackColor As Long
Private mForeColor As Long
Private mFrameBackColor As Long
Private mFrameForeColor As Long
Private mLabelBackColor As Long
Private mLabelForeColor As Long
Private mVendorTitle As String

Public Property Get getname() As Variant
    getname = mCompName
End Property

Public Property Let getname(ByVal NewVal As Variant)
    mCompName = CStr(NewVal & "")
    txt_3bc.Text = mCompName
End Property

Public Property Get Week_No() As Variant
    Week_No = mWeekNo
End Property

Public Property Let Week_No(ByVal NewVal As Variant)
    mWeekNo = CStr(NewVal & "")
    txt_3b4.Text = mWeekNo
End Property

Public Property Get Time_Int() As Variant
    Time_Int = mTimeInt
End Property

Public Property Let Time_Int(ByVal NewVal As Variant)
    mTimeInt = NewVal
End Property

Public Property Get getpass() As Variant
    getpass = mUserPass
End Property

Public Property Let getpass(ByVal NewVal As Variant)
    mUserPass = CStr(NewVal & "")
    txt_3b8.Text = mUserPass
End Property

Public Property Get getbackcolor() As Long
    getbackcolor = mBackColor
End Property

Public Property Let getbackcolor(ByVal NewVal As Long)
    mBackColor = NewVal
    UserControl.BackColor = NewVal
End Property

Public Property Get getforecolor() As Long
    getforecolor = mForeColor
End Property

Public Property Let getforecolor(ByVal NewVal As Long)
    mForeColor = NewVal
    UserControl.ForeColor = NewVal
End Property

Public Property Get getframebackcolor() As Long
    getframebackcolor = mFrameBackColor
End Property

Public Property Let getframebackcolor(ByVal NewVal As Long)
    mFrameBackColor = NewVal
End Property

Public Property Get getframeforecolor() As Long
    getframeforecolor = mFrameForeColor
End Property

Public Property Let getframeforecolor(ByVal NewVal As Long)
    mFrameForeColor = NewVal
End Property

Public Property Get getlabelbackcolor() As Long
    getlabelbackcolor = mLabelBackColor
End Property

Public Property Let getlabelbackcolor(ByVal NewVal As Long)
    mLabelBackColor = NewVal
End Property

Public Property Get getlabelforecolor() As Long
    getlabelforecolor = mLabelForeColor
End Property

Public Property Let getlabelforecolor(ByVal NewVal As Long)
    mLabelForeColor = NewVal
End Property

Public Sub Comp_Resize()
    UserControl.Width = UserControl.Parent.ScaleWidth
End Sub

Public Sub cont_resize()
    Call Comp_Resize
End Sub

Private Sub UserControl_Initialize()
    mVendorTitle = "Accurate  Computer "
    txt_3c0.Text = Format(Date, "dd Mmm yyyy")
End Sub
