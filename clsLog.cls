VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder "Library"

Private fso As Object, oFile As Object
Private pPath As String
Private p_iWarn() As Long '0 = total number of warning
Private mIsDetailMode As Boolean
Private mDataSheetSystem As New DataSheetSystem
Private UI As New clsUIManager

Public Enum WarningType
    
    'DataSheetFormatCannotRead = 1
    frmForceExtract_objNotFound = 1
    duplicateLabelInSummary = 2
    missingLabelInSummary = 3
    failToCreatePDF = 4
    DuplicateObjName = 5
    failToRegconizeConnMatchMethod = 6
    failToMatchAnySectionForConnForceExtract = 7
    CannotFindWSinWSData = 8
    EmptyWsNameInSummary = 9
    NoWorksheetFoundInWorkbook = 10
    missingJointCoor = 11
    unexpectedResult = 12
    duplicateDesignWorksheet = 13
    InvalidAddress = 14
    DuplicateIOTagName = 15
'    objRepeatedname = 3
'    objNotFound = 4 'jt cannot be found for joint assignment data. New joint is created.
'    objAssignment_WrongDataType = 5 'Wrong Data Type. Record Skip.
'    jtRestraintInputWrong = 6 'Joint restraint input is not any one of the recgonized input data. Record skipped. User shall check the input.
'    failToConvertNameToID = 7
'
'    strFamObjNotFound = 8
'    strFamObjMasterTableNotFound = 9
'    strFamObjPropNameNotFoundInMasterTable = 10
''    frmRepeatedname = 6
''    frmNotFound = 7 'jt cannot be found for joint assignment data. New joint is created.
''    frmAssignment_WrongDataType = 8 'Wrong Data Type. Record Skip.
''    linkRepeatedname = 9
''    linkNotFound = 10 'Wrong Data Type. Record Skip.
''    linkAssignment_WrongDataType = 11 'Wrong Data Type. Record Skip.
''    loadPatRepeatedname = 12
End Enum

Public Enum ErrorType
    DataSheetFormatCannotRead = 1
End Enum
Public Sub Class_Initialize()
    gInLogInit = True

    Dim folderPath As String
    Dim filePath As String
    Dim fileNumber As Integer
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Define the folder path and file path
    folderPath = Environ("LocalAppData") & "\DesignMasterAddin\"
    pPath = folderPath & "log.txt"
    
    ' Check if the folder exists
    If Dir(folderPath, vbDirectory) = "" Then
        ' If the folder doesn't exist, create it
        MkDir folderPath
    End If
    If fso.FileExists(pPath) Then
        '8 = ForAppending. Keep a live handle so CloseFile and WriteLog are safe
        'before CreateNewFile replaces the log for the next operation.
        Set oFile = fso.OpenTextFile(pPath, 8, True)
    Else
        Set oFile = fso.CreateTextFile(pPath)
    End If
    GoTo ExitSub
    
Err:
    'Cannot Find the path. Get user input of the input path
    pPath = mDataSheetSystem.prop("logFilePath", "path")
    If pPath = vbNullString Then
        MsgBox "Failed to save log file. Please select a folder for saving log file."
        pPath = UI.GetFolderPath(title:="Please choose a folder for saving log file")
        If pPath = vbNullString Then
            End
        End If
        pPath = pPath & "\Log.txt"
    End If
    
    Resume Next
    Exit Sub
ExitSub:
    On Error Resume Next
    mDataSheetSystem.prop("logFilePath", "path") = pPath
    Err.Clear
    On Error GoTo 0
    gInLogInit = False
End Sub

Property Let path(str As String)
    pPath = str
End Property
Sub CreateLogFile()
    Dim folderPath As String
    Dim filePath As String
    Dim fileNumber As Integer
    
    ' Define the folder path and file path
    folderPath = Environ("LocalAppData") & "\DesignMasterAddin\"
    filePath = folderPath & "log.txt"
    
    ' Check if the folder exists
    If Dir(folderPath, vbDirectory) = "" Then
        ' If the folder doesn't exist, create it
        MkDir folderPath
    End If
    
End Sub
Public Sub CreateNewFile(isDetailMode As Boolean)
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    On Error GoTo CleanCache
    If Not oFile Is Nothing Then oFile.Close
    Set oFile = Nothing
    Set oFile = fso.CreateTextFile(pPath)
    On Error GoTo 0
    ReDim p_iWarn(14)
    oFile.WriteLine "Start at " & Format(Date, "dd MMM yyyy") & "-" & Time() & vbCrLf
    mIsDetailMode = isDetailMode
    
    Exit Sub
CleanCache:
    On Error Resume Next
    If Not oFile Is Nothing Then oFile.Close
    Set oFile = Nothing
    Set oFile = fso.CreateTextFile(pPath)
    On Error GoTo 0
    Resume Next
End Sub

Public Sub WriteLogInDetailMode(sText As String)
    If oFile Is Nothing Then Exit Sub
    If mIsDetailMode Then oFile.WriteLine sText
End Sub

Public Sub WriteLog(sText As String)
    If oFile Is Nothing Then Exit Sub
    oFile.WriteLine sText
End Sub

Public Sub WriteLogWithTime(sText As String, Optional isAddBlankLine As Boolean = False)
    If oFile Is Nothing Then Exit Sub
    oFile.WriteLine sText & " (Timestamp - " & Time() & ")"
    If isAddBlankLine Then oFile.WriteLine ""
End Sub

Public Sub RaiseWarning(sText As String, warningname As WarningType)
    If oFile Is Nothing Then Exit Sub
    oFile.WriteLine "WARNING(" & warningname & "): " & sText
    p_iWarn(0) = p_iWarn(0) + 1
    p_iWarn(warningname) = p_iWarn(warningname) + 1

End Sub

'Public Sub RaiseError(sText As String, errName As ErrorType)
'    oFile.WriteLine "Error(" & errName & "): " & sText
'    MsgBox
'End Sub

Public Sub DisplayLog()
    
    Dim tempData As Variant
    
    tempData = Shell("notepad.exe " & pPath, vbNormalFocus)
    
End Sub
Public Sub CloseFile(Optional isShowMsgBox As Boolean = False)
    Dim warnCount As Long
    If oFile Is Nothing Then Exit Sub
    On Error GoTo Fail
    oFile.WriteLine vbCrLf & "Completed at " & Format(Date, "dd MMM yyyy") & "-" & Time() & vbCrLf
    On Error Resume Next
    warnCount = p_iWarn(0)
    On Error GoTo Fail
    If Not warnCount = 0 Then oFile.WriteLine "WARNING: There are " & CStr(warnCount) & " number of warnings recorded. Please Check!"
    oFile.Close
    Set oFile = Nothing
    Exit Sub
Fail:
    Set oFile = Nothing
    
'    If isShowMsgBox Then
'        If p_iWarn(0) = 0 Then
'            MsgBox "Completed."
'        Else
'            MsgBox "Completed with " & CStr(p_iWarn(0)) & " number of warnings recorded. Please Check!"
'        End If
'    End If
End Sub
Public Sub HandleError(ByVal sRoutineName As String, _
                        ByVal sErrorNo As String, _
                        ByVal sErrorDescription As String)
    Dim sMessage As String
    sMessage = "Err " & sErrorNo & " - " & sErrorDescription
    Call MsgBox(sMessage, vbCritical, sRoutineName & " - Error")
    'Resume Next
    Call LogFile_WriteError(sRoutineName, sMessage)
    
   'End
End Sub

Private Function LogFile_WriteError(ByVal sRoutineName As String, _
                                   ByVal sMessage As String)
    Dim sText As String
        
   On Error GoTo ErrorHandler

'   path = "C:\Users\lucasleung\Desktop\TEST GSA\Debug Log.txt"
'   If (fso Is Nothing) Then
'      Set fso = New FileSystemObject
'   End If
'   If (oFile Is Nothing) Then
'      If (fso.FileExists(path) = False) Then
'         Set oFile = fso.OpenTextFile(path, IOMode.ForWriting, True)
'      Else
'         Set oFile = fso.OpenTextFile(path, IOMode.ForAppending)
'      End If
'   End If
   sText = sText & vbNullString & vbCrLf
   sText = sText & Format(Date, "dd MMM yyyy") & "-" & Time() & vbCrLf
   sText = sText & " " & sRoutineName & vbCrLf
   sText = sText & " " & sMessage & vbCrLf
   oFile.WriteLine sText
   oFile.Close
   Set oFile = Nothing
   Exit Function
ErrorHandler:
   Set oFile = Nothing
   Call MsgBox("Unable to write to log file", vbCritical, "LogFile_WriteError")
End Function

Public Property Get numOfWarning(Optional warningname As WarningType = 0) As Long
    numOfWarning = p_iWarn(warningname)
End Property





