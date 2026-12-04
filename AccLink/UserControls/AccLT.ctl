VERSION 5.00
Begin VB.UserControl AccLT
   ClientHeight    =   345
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2655
   Begin VB.ComboBox cboLookup
      Height          =   315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   2640
   End
End
Attribute VB_Name = "AccLT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mBoundColumn As String
Private mColumnCount As Integer
Private mColumnHeads As Boolean
Private mColumnWidths As String
Private mCheckboxes As Boolean
Private mLocked As Boolean
Private mMsetflag As Boolean
Private mValue As Variant
Private mRowSource As ADODB.Recordset

Public Property Get BackColor() As OLE_COLOR
    BackColor = UserControl.BackColor
End Property

Public Property Let BackColor(ByVal NewVal As OLE_COLOR)
    UserControl.BackColor = NewVal
    cboLookup.BackColor = NewVal
End Property

Public Property Get ForeColor() As OLE_COLOR
    ForeColor = UserControl.ForeColor
End Property

Public Property Let ForeColor(ByVal NewVal As OLE_COLOR)
    UserControl.ForeColor = NewVal
    cboLookup.ForeColor = NewVal
End Property

Public Property Get Enabled() As Boolean
    Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal NewVal As Boolean)
    UserControl.Enabled = NewVal
    cboLookup.Enabled = NewVal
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

Public Property Get BoundColumn() As String
    BoundColumn = mBoundColumn
End Property

Public Property Let BoundColumn(ByVal NewVal As String)
    mBoundColumn = NewVal
End Property

Public Property Get Checkboxes() As Boolean
    Checkboxes = mCheckboxes
End Property

Public Property Let Checkboxes(ByVal NewVal As Boolean)
    mCheckboxes = NewVal
End Property

Public Property Get ColumnCount() As Integer
    ColumnCount = mColumnCount
End Property

Public Property Let ColumnCount(ByVal NewVal As Integer)
    mColumnCount = NewVal
End Property

Public Property Get ColumnHeads() As Boolean
    ColumnHeads = mColumnHeads
End Property

Public Property Let ColumnHeads(ByVal NewVal As Boolean)
    mColumnHeads = NewVal
End Property

Public Property Get ColumnWidths() As String
    ColumnWidths = mColumnWidths
End Property

Public Property Let ColumnWidths(ByVal NewVal As String)
    mColumnWidths = NewVal
End Property

Public Property Get Locked() As Boolean
    Locked = mLocked
End Property

Public Property Let Locked(ByVal NewVal As Boolean)
    mLocked = NewVal
    cboLookup.Locked = NewVal
End Property

Public Property Get Msetflag() As Boolean
    Msetflag = mMsetflag
End Property

Public Property Let Msetflag(ByVal NewVal As Boolean)
    mMsetflag = NewVal
End Property

Public Property Get Value() As Variant
    If IsEmpty(mValue) Then
        Value = cboLookup.Text
    Else
        Value = mValue
    End If
End Property

Public Property Let Value(ByVal NewVal As Variant)
    mValue = NewVal
    cboLookup.Text = CStr(NewVal & "")
End Property

Public Property Set Value(ByRef NewObj As Object)
    If TypeOf NewObj Is ADODB.Recordset Then
        Set mRowSource = NewObj
    End If
End Property

Public Property Get Text() As String
    Text = cboLookup.Text
End Property

Public Property Let Text(ByVal NewVal As String)
    cboLookup.Text = NewVal
    mValue = NewVal
End Property

Public Property Get RowSource() As ADODB.Recordset
    Set RowSource = mRowSource
End Property

Public Property Set RowSource(ByRef NewRs As ADODB.Recordset)
    Set mRowSource = NewRs
End Property

Public Sub Refresh()
    UserControl.Refresh
End Sub

Public Sub Clear()
    cboLookup.Clear
    mValue = ""
End Sub

Public Sub AddItem(ByVal pItem As String, Optional ByVal pIndex As Variant)
    If IsMissing(pIndex) Then
        cboLookup.AddItem pItem
    Else
        cboLookup.AddItem pItem, CInt(pIndex)
    End If
End Sub

Public Sub SaveSelectedAccounts(Optional ByVal pAlsoTmpSelection As Boolean = False)
    Dim i As Integer
    gCon.Execute "Delete from Ldr1"
    If pAlsoTmpSelection Then
        gCon.Execute "Delete from TmpSelectionAcc"
    End If
    For i = 0 To cboLookup.ListCount - 1
        gCon.Execute "Insert into Ldr1(Acc_code) values('" & Replace(cboLookup.List(i), "'", "''") & "')"
        If pAlsoTmpSelection Then
            gCon.Execute "Insert into TmpSelectionAcc(Acc_code) values('" & Replace(cboLookup.List(i), "'", "''") & "')"
        End If
    Next i
End Sub

Public Sub AddSrNo()
    Dim rsAcc As New ADODB.Recordset
    rsAcc.Open "select Acc_Code,Name from AccMst", gCon, adOpenDynamic, adLockOptimistic
    gCon.Execute "Delete from Ldr1"
    Do While Not rsAcc.EOF
        gCon.Execute "Insert into Ldr1(Acc_Code) values('" & rsAcc!acc_code & "')"
        rsAcc.MoveNext
    Loop
    rsAcc.Close
End Sub
