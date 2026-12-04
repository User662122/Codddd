Attribute VB_Name = "ModPrintFile"
Option Explicit

' =============================================================================
' Module/Object : ModPrintFile (Modules/ModPrintFile.bas)
' Raw DOS Spooler Printing via winspool.drv (0x01034bf0 .. 0x01035ca0)
' =============================================================================

Private Type DOCINFO
    pDocName As String
    pOutputFile As String
    pDatatype As String
End Type

Private Declare Function OpenPrinter Lib "winspool.drv" Alias "OpenPrinterA" ( _
    ByVal pPrinterName As String, ByRef phPrinter As Long, ByVal pDefault As Long) As Long
Private Declare Function StartDocPrinter Lib "winspool.drv" Alias "StartDocPrinterA" ( _
    ByVal hPrinter As Long, ByVal Level As Long, ByRef pDocInfo As DOCINFO) As Long
Private Declare Function StartPagePrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long
Private Declare Function WritePrinter Lib "winspool.drv" ( _
    ByVal hPrinter As Long, ByVal pBuf As String, ByVal cdBuf As Long, ByRef pcWritten As Long) As Long
Private Declare Function EndPagePrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long
Private Declare Function EndDocPrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long
Private Declare Function ClosePrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long

Public Sub Proc_01034bf0( _
    ByVal pFilePath As String, _
    Optional ByVal pPrinterName As String = "", _
    Optional ByVal pHeaderEsc As String = "", _
    Optional ByVal pCompressed As Integer = 0, _
    Optional ByVal pDraft As Integer = 0, _
    Optional ByVal pFormFeed As Integer = 0, _
    Optional ByVal pInitPrinter As Integer = -1)

    Dim hPrinter As Long
    Dim uDocInfo As DOCINFO
    Dim sUsePrinter As String
    Dim iFile As Integer
    Dim sLine As String

    On Error GoTo ErrHandler
    If Not Proc_010357b0(pFilePath) Then
        MsgBox "File " & pFilePath & " does not exists", vbInformation, "Printer Error Information"
        Exit Sub
    End If

    sUsePrinter = IIf(Trim(pPrinterName) = "", Printer.DeviceName, pPrinterName)
    If OpenPrinter(sUsePrinter, hPrinter, 0&) = 0 Then
        MsgBox "The Printer Name (" & sUsePrinter & ") wasn't recognized.", vbInformation, "Printer Error Information"
        Exit Sub
    End If

    uDocInfo.pDocName = Proc_01035660(pFilePath)
    uDocInfo.pOutputFile = vbNullString
    uDocInfo.pDatatype = "RAW"

    Call StartDocPrinter(hPrinter, 1&, uDocInfo)
    Call StartPagePrinter(hPrinter)

    If pInitPrinter = -1 Then
        Call Proc_010355c0(hPrinter, Chr$(27) & "@")
    End If
    If pCompressed <> 0 Then
        Call Proc_010355c0(hPrinter, Chr$(15))
    End If
    If Trim(pHeaderEsc) <> "" Then
        Call Proc_010355c0(hPrinter, pHeaderEsc & vbCrLf)
    End If

    iFile = FreeFile
    Open pFilePath For Input As #iFile
    Do While Not EOF(iFile)
        Line Input #iFile, sLine
        Call Proc_010355c0(hPrinter, sLine & vbCrLf)
    Loop
    Close #iFile

    If pFormFeed <> 0 Then
        Call Proc_010355c0(hPrinter, Chr$(12))
    End If

    Call EndPagePrinter(hPrinter)
    Call EndDocPrinter(hPrinter)
    Call ClosePrinter(hPrinter)
    Exit Sub

ErrHandler:
    If hPrinter <> 0 Then Call ClosePrinter(hPrinter)
    Call Error_Log("ModPrintFile", "Proc_01034bf0", Err.Number, Err.Description)
End Sub

Public Sub Proc_010355c0(ByRef phPrinter As Long, ByVal pText As String)
    Dim lWritten As Long
    If Len(pText) > 0 Then
        Call WritePrinter(phPrinter, pText, Len(pText), lWritten)
    End If
End Sub

Public Function Proc_01035660(ByVal pFilePath As String) As String
    Dim iPos As Integer
    For iPos = Len(pFilePath) To 1 Step -1
        If Mid$(pFilePath, iPos, 1) = "\" Then
            Proc_01035660 = Mid$(pFilePath, iPos + 1)
            Exit Function
        End If
    Next iPos
    Proc_01035660 = pFilePath
End Function

Public Function Proc_010357b0(ByVal pFilePath As String) As Boolean
    On Error GoTo ErrHandler
    Proc_010357b0 = (Trim(pFilePath) <> "" And Dir(pFilePath) <> "")
    Exit Function
ErrHandler:
    Proc_010357b0 = False
    Call Error_Log("ModPrintFile", "Proc_010357b0", Err.Number, Err.Description)
End Function

Public Sub Proc_01035880(ByVal pErrContext As String)
    If Err.Number <> 0 Then
        MsgBox pErrContext & vbCrLf & _
               "Error number: " & CStr(Err.Number) & vbCrLf & _
               "Description:  " & Err.Description, vbExclamation, "Error Window"
    End If
End Sub

Public Sub Proc_01035ca0(ByRef pOutLabel As Variant)
    pOutLabel = "  Witout Op. Bal."
End Sub
