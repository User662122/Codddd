VERSION 5.00
Begin VB.UserControl AccText
   ClientHeight    =   315
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1815
   Begin VB.TextBox cbo_3a8
      Height          =   285
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   1800
   End
End
Attribute VB_Name = "AccText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mBoxType As String
Private mDataFormat As String
Private mBlankDate As String
Private mFocusColor As OLE_COLOR
Private mDisableColor As OLE_COLOR
Private mConvertUCase As Boolean
Private mMsetflag As Boolean

Public Property Get Text() As String
    Text = cbo_3a8.Text
End Property

Public Property Let Text(ByVal NewVal As String)
    cbo_3a8.Text = NewVal
End Property

Public Property Get Value() As Variant
    Value = cbo_3a8.Text
End Property

Public Property Let Value(ByVal NewVal As Variant)
    cbo_3a8.Text = CStr(NewVal & "")
End Property

Public Property Get Msetflag() As Boolean
    Msetflag = mMsetflag
End Property

Public Property Let Msetflag(ByVal NewVal As Boolean)
    mMsetflag = NewVal
End Property

Public Property Get Enabled() As Boolean
    Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal NewVal As Boolean)
    UserControl.Enabled = NewVal
    cbo_3a8.Enabled = NewVal
End Property

Public Property Get Locked() As Boolean
    Locked = cbo_3a8.Locked
End Property

Public Property Let Locked(ByVal NewVal As Boolean)
    cbo_3a8.Locked = NewVal
End Property

Public Property Get ToolTipText() As String
    ToolTipText = cbo_3a8.ToolTipText
End Property

Public Property Let ToolTipText(ByVal NewVal As String)
    cbo_3a8.ToolTipText = NewVal
End Property

Public Property Get PasswordChar() As String
    PasswordChar = cbo_3a8.PasswordChar
End Property

Public Property Let PasswordChar(ByVal NewVal As String)
    cbo_3a8.PasswordChar = NewVal
End Property

Public Property Get ConvertUCase() As Boolean
    ConvertUCase = mConvertUCase
End Property

Public Property Let ConvertUCase(ByVal NewVal As Boolean)
    mConvertUCase = NewVal
End Property

Public Property Get BoxType() As String
    BoxType = mBoxType
End Property

Public Property Let BoxType(ByVal NewVal As String)
    mBoxType = UCase(Trim(NewVal))
    If mBoxType = "T" Then
        mDataFormat = ""
    ElseIf mBoxType = "N" Then
        mDataFormat = "##########"
    ElseIf mBoxType = "C" Then
        mDataFormat = "dd/mm/yyyy"
    End If
End Property

Public Property Get BlankDate() As String
    BlankDate = mBlankDate
End Property

Public Property Let BlankDate(ByVal NewVal As String)
    mBlankDate = NewVal
End Property

Public Property Get DataFormat() As String
    DataFormat = mDataFormat
End Property

Public Property Let DataFormat(ByVal NewVal As String)
    mDataFormat = NewVal
    If mBoxType = "N" And mDataFormat <> "" Then
        cbo_3a8.Text = Format(cbo_3a8.Text, mDataFormat)
    End If
End Property

Public Property Get FocusColor() As OLE_COLOR
    FocusColor = mFocusColor
End Property

Public Property Let FocusColor(ByVal NewVal As OLE_COLOR)
    mFocusColor = NewVal
End Property

Public Property Get DisableColor() As OLE_COLOR
    DisableColor = mDisableColor
End Property

Public Property Let DisableColor(ByVal NewVal As OLE_COLOR)
    mDisableColor = NewVal
End Property

Public Function Chk_Date() As Boolean
    Chk_Date = IsValidDateDDMMYYYY(cbo_3a8.Text)
End Function

Private Sub cbo_3a8_Change()
    If mBoxType = "C" Then
        If Len(Trim(cbo_3a8.Text)) = 2 Or Len(Trim(cbo_3a8.Text)) = 5 Then
            cbo_3a8.Text = Trim(cbo_3a8.Text) & "/"
            cbo_3a8.SelStart = Len(cbo_3a8.Text)
        End If
    End If
End Sub

Private Sub cbo_3a8_GotFocus()
    cbo_3a8.BackColor = mFocusColor
End Sub

Private Sub cbo_3a8_KeyDown(KeyCode As Integer, Shift As Integer)
    If mBoxType = "C" And KeyCode = 115 Then
        Call Proc_00718200(Me)
    End If
End Sub

Private Sub cbo_3a8_LostFocus()
    cbo_3a8.BackColor = &H80000005
    If mConvertUCase Then
        cbo_3a8.Text = UCase(cbo_3a8.Text)
    End If
    If mBoxType = "N" Then
        If Trim(cbo_3a8.Text) = "" Then
            cbo_3a8.Text = "0"
        ElseIf Not IsNumeric(cbo_3a8.Text) Then
            MsgBox "Please Enter Numeric Value Only", vbInformation, "Message"
            cbo_3a8.SetFocus
            Exit Sub
        End If
        If mDataFormat <> "" Then
            cbo_3a8.Text = Format(cbo_3a8.Text, mDataFormat)
        End If
    ElseIf mBoxType = "C" Then
        If Trim(cbo_3a8.Text) <> "" Then
            If Not IsDate(cbo_3a8.Text) Then
                MsgBox "Please Enter Date Value Only", vbInformation, "Message"
                cbo_3a8.SetFocus
                Exit Sub
            End If
            cbo_3a8.Text = UCase(Format(cbo_3a8.Text, "dd/mm/yyyy"))
        End If
    End If
End Sub

Private Sub UserControl_Initialize()
    mBoxType = "T"
    mDataFormat = ""
    mFocusColor = &HC0FFC0
    mDisableColor = &H80000005
    mBlankDate = "01-JAN-1900"
End Sub
