VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SummaryToWS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder("Operation.SummaryToWS")
'System and Library
Private mCompleteMessageAddition As String
Private mTerminateMessageMain As String, mTerminateMessageAddition As String
Private Const mOperName = "SummaryToWs"

Private genFuncs As New clsGeneralFunctions, wsInteract As New clsWorksheetsInteraction
Private collMethod As New LibCollectionMethod, console As New Debugger
Private DsSys As New DataSheetSystem


'Summary
Private sumWS As Worksheet, columnTags As Object 'a dictionary that contains all column tags data in the summary sheet
Private targetWsTags As Object 'a dictionary that contains all 'targetWS' Tag in the summary sheet
Private fRow_summary As Long, lRow_summary As Long, rows As Long
Private activeRows() As Boolean 'The rows that will be updated/ calculated, which = selected rows + (bolded rows), based 1
Private activeOutputCols As Object 'a dictionary that contains all active output columns to be written back to the summary sheet after calculation
Private df_sum As clsDataFrame

Private dataWS As Worksheet, designGroupWS As Worksheet
Private designWorksheetsIO As Object 'a dictionary that contains all designWorksheet input/output data (dictionary of 'DesignWsOP' Object)
Private designWsGroups As Object 'a dictionary that contains all desing Ws Group data

'Userform and Print PDF variables
Private isBoldedOnly As Boolean, isOutputPDF As Boolean, isIncludePrefix As Boolean
Private myFilePath As String
Private strCount As String, countPDF As Long
Private countSucessful As Long, countTotal As Long 'count how many rows of data are sucessfully transferred.

Private isMissingKey As Boolean
Private mRunProblems As String

'For time checking and efficiency study
Private startTime_Initialize As Double, endTime_Initialize As Double, totalTime_Initialize As Double
Private startTime As Double, endTime As Double
Private totalTime_ReadSummaryDataToDF As Double, totalTime_ReadDesignWorksheetIOData As Double
Private totalTime_ReadDesignGroupData As Double, totalTime_FormColumnTags As Double
Private totalTime_IdentifyActiveRows As Double
Private startTime_WriteData As Double, endTime_WriteData As Double, totalTime_WriteData As Double
Private startTime_Cal As Double, endTime_Cal As Double, totalTime_Cal As Double
Private startTime_ReadData As Double, endTime_ReadData As Double, totalTime_ReadData As Double
Private startTime_TransferData As Double, endTime_TransferData As Double, totalTime_TransferData As Double

Public Property Get CompleteMessageAddition() As String
    CompleteMessageAddition = mCompleteMessageAddition
End Property

Public Property Get TerminateMessageMain() As String
    TerminateMessageMain = mTerminateMessageMain
End Property

Public Property Get TerminateMessageAddition() As String
    TerminateMessageAddition = mTerminateMessageAddition
End Property

Public Function Main(Optional summarySheet As Worksheet) As Integer
    Dim i As Long, ret As Integer
    
    On Error GoTo Unexpected
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.FormatStaleValues = False
    g_log.WriteLog "Operation: 'SummaryToDsWs' Started."
    
    ret = Initialize
    If Not ret = 0 Then GoTo ExitFunc
    
    ret = GetUserInput
    If Not ret = 0 Then
        g_log.WriteLog "Userform canceled. Exit Operation."
        mTerminateMessageMain = "Userform canceled. Exit Operation."
        GoTo ExitFunc
    End If
    
    startTime_Initialize = Timer
    
    startTime = Timer
    ret = ReadSummaryDataToDF
    If Not ret = 0 Then
        StopWithHelp "No data rows were read from the summary sheet.", _
            "Row 1 must contain the column headers, including targetWS. Select data rows below that header. The row directly used as the header row is row 1, and the selected rows are the records to transfer."
        GoTo ExitFunc
    End If
    endTime = Timer
    totalTime_ReadSummaryDataToDF = endTime - startTime
    
    startTime = Timer
    ret = ReadDesignWorksheetIOData
    If Not ret = 0 Then
        g_log.WriteLog "Fail to read worksheet Input/Output data. Exit Operation."
        GoTo ExitFunc
    End If
    endTime = Timer
    totalTime_ReadDesignWorksheetIOData = endTime - startTime
    
    startTime = Timer
    ret = ReadDesignGroupData
    If Not ret = 0 Then
        g_log.WriteLog "Fail to read Design Worksheet Group data. Exit Operation."
        GoTo ExitFunc
    End If
    endTime = Timer
    totalTime_ReadDesignGroupData = endTime - startTime
    
    startTime = Timer
    ret = FormColumnTags
    If Not ret = 0 Then
    End If
    endTime = Timer
    totalTime_FormColumnTags = endTime - startTime
    
    startTime = Timer
    ret = IdentifyActiveRows
    If Not ret = 0 Then
    End If
    endTime = Timer
    totalTime_IdentifyActiveRows = endTime - startTime
    
    endTime_Initialize = Timer
    totalTime_Initialize = endTime - startTime
    
    g_log.WriteLog "Summary Worksheet: " & sumWS.Name
    g_log.WriteLog "Row Range: " & fRow_summary & " to " & lRow_summary
    
    startTime_TransferData = Timer
    ret = TransferDataFromSummary
    If Not ret = 0 Then
    End If
    endTime_TransferData = Timer
    totalTime_TransferData = endTime_TransferData - startTime_TransferData
    
    ret = WriteResultToSummary
    If Not ret = 0 Then
    End If
    
    Application.ScreenUpdating = True
    Application.Calculation = xlAutomatic
    Application.FormatStaleValues = True
    Application.StatusBar = False
    DisplayTimeUsed
    
    mCompleteMessageAddition = countSucessful & " out of " & countTotal & " number of worksheets' data are sucessfully transferred."
    If mRunProblems <> vbNullString Then
        If Len(mRunProblems) > 1200 Then mRunProblems = left$(mRunProblems, 1200) & vbCrLf & "(See View Log for the rest.)"
        mCompleteMessageAddition = mCompleteMessageAddition & vbCrLf & vbCrLf & "Some items were skipped:" & vbCrLf & mRunProblems & "The same notes are in the log. Use Design Master 4.2 > View Log."
    End If
    Exit Function
ExitFunc:
    RestoreExcelState
    Main = -1
    If mTerminateMessageMain = vbNullString Then
        mTerminateMessageMain = "Put Data stopped before it could finish." & vbCrLf & vbCrLf & _
            "How to fix:" & vbCrLf & "Use Design Master 4.2 > View Log and read the last PROBLEM line."
    End If
    Exit Function
Unexpected:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    RestoreExcelState
    On Error Resume Next
    g_log.WriteLog "PROBLEM: Excel error " & errNum & ": " & errDesc
    g_log.WriteLog "HOW TO FIX: Read the log lines above this error. Check the sheet name, the row 1 headers, and the cell address named in WSData."
    On Error GoTo 0
    mTerminateMessageMain = "Put Data stopped because Excel reported: " & errDesc & " (" & errNum & ")." & vbCrLf & vbCrLf & _
        "How to fix:" & vbCrLf & _
        "1. Use Design Master 4.2 > View Log and read the last PROBLEM line." & vbCrLf & _
        "2. If a cell is named, open it and fix an error such as #REF!, #DIV/0!, #N/A, or #VALUE!." & vbCrLf & _
        "3. If a sheet is named, make the sheet tab match that name exactly." & vbCrLf & _
        "4. Run Put Data again."
    Main = -1
End Function

Private Sub RestoreExcelState()
    Application.ScreenUpdating = True
    Application.Calculation = xlAutomatic
    Application.FormatStaleValues = True
    Application.StatusBar = False
End Sub

Private Sub StopWithHelp(ByVal problem As String, ByVal howToFix As String)
    On Error Resume Next
    g_log.WriteLog "PROBLEM: " & problem
    g_log.WriteLog "HOW TO FIX: " & howToFix
    On Error GoTo 0
    mTerminateMessageMain = problem & vbCrLf & vbCrLf & "How to fix:" & vbCrLf & howToFix
End Sub

Private Sub NoteProblem(ByVal problem As String, ByVal howToFix As String)
    On Error Resume Next
    g_log.WriteLog "PROBLEM: " & problem
    g_log.WriteLog "HOW TO FIX: " & howToFix
    On Error GoTo 0
    mRunProblems = mRunProblems & problem & vbCrLf & "How to fix: " & howToFix & vbCrLf & vbCrLf
End Sub

Private Function Initialize(Optional summarySheet As Worksheet) As Integer
    'On Error GoTo ExitFunc:
    Dim rng As Variant, coll As Collection
    'Dim colTag As ColumnTag
    Dim i As Long
    
    Set DsSys = New DataSheetSystem
    Set columnTags = CreateObject("Scripting.Dictionary")
    Set targetWsTags = CreateObject("Scripting.Dictionary")
    Set designWorksheetsIO = CreateObject("Scripting.Dictionary")
    Set designWsGroups = CreateObject("Scripting.Dictionary")

    Set activeOutputCols = CreateObject("Scripting.Dictionary")
    
    Set dataWS = wsInteract.setWorksheet("WSData", isSkipErr:=True)
    If dataWS Is Nothing Then
        Dim oper As New InitializeWorkbook
        oper.InitializeWSData ("WSData")
        StopWithHelp "This workbook has no WSData sheet, so Put Data does not know which design cells to use.", _
            "On the Design Master 4.2 tab, click Set Up Workbook. Then, in WSData row 1, type each design sheet name. In column A of the header row type rRow_tarWSData. Under each name, list the input name, its cell address, the output name, and its cell address."
        GoTo ExitFunc:
    End If
    
    Set designGroupWS = wsInteract.setWorksheet("DesignWsGroupData", isSkipErr:=True)
    
    If summarySheet Is Nothing Then Set sumWS = ActiveSheet
    Set coll = wsInteract.FindAll(sumWS.rows(1), "targetWS")
    If coll.count = 0 Then
        StopWithHelp "Row 1 of '" & sumWS.Name & "' has no targetWS label.", _
            "In row 1, type targetWS in the column that names the design worksheet for each record. Capitalisation does not matter. Each data row in that column must contain a design sheet name from WSData row 1, or a group name from DesignWsGroupData."
        Initialize = -1
        Exit Function
    End If

    Exit Function
ExitFunc:
    Initialize = -1
    If mTerminateMessageMain = vbNullString Then mTerminateMessageMain = "Unexpected Error in 'SummaryToWS.Initialize'"
End Function

Private Function GetUserInput() As Integer
    Dim ret As Integer
    
    If gPresetRange <> vbNullString Then
        Dim preset As String
        preset = gPresetRange
        gPresetRange = vbNullString
        isBoldedOnly = False
        isOutputPDF = False
        isIncludePrefix = False
        fRow_summary = sumWS.Range(preset).row
        lRow_summary = sumWS.Range(preset).rows.count + fRow_summary - 1
        Exit Function
    End If
    
    'Create user form for getting user input range
    Dim form As UFBasic
    Dim textBox1 As msForms.Textbox
    Dim CheckBox1 As msForms.checkbox, CheckBox2 As msForms.checkbox, CheckBox3 As msForms.checkbox
    Dim Textbox As msForms.Textbox
    
    'dim rng as Range, dim rng2 as Range
    Set form = New UFBasic
    form.Initialize 300, True
    form.AddRngInputBox textBox1, "Please select the Rows for design", Selection.address
    form.AddCheckBox CheckBox1, "is Output to the Bolded Rows Only?", isCheck:=False
    form.AddCheckBox CheckBox2, "Print PDF?"
    form.AddCheckBox CheckBox3, "Include target worksheet's name as prefix of PDF?", isCheck:=False
    form.AdjustHeight
    LoadUserInput CheckBox1, CheckBox2, CheckBox3
    form.Show
    
    If form.CloseState = 0 Then
        'Get Input
        isBoldedOnly = CheckBox1.value
        isOutputPDF = CheckBox2.value
        isIncludePrefix = CheckBox3.value
        fRow_summary = Range(textBox1.Text).rows(1).row
        lRow_summary = Range(textBox1.Text).rows.count + fRow_summary - 1
        SaveUserInput
    Else
        ret = -1
        GoTo ExitFunc
    End If
    
    If isOutputPDF Then
        Dim UI As New clsUIManager
        myFilePath = UI.GetFolderPath(DsSys.prop("OutputFolderPath", "path"))
        If myFilePath = vbNullString Then
            ret = -1
            GoTo ExitFunc
        End If
        DsSys.prop("OutputFolderPath", "path") = myFilePath & "\"
    End If
    
ExitFunc:
    GetUserInput = ret
End Function

Private Function SaveUserInput() As Integer
    Dim propGrpName As String
    
    propGrpName = sumWS.Name & mOperName
    g_log.WriteLogInDetailMode "Saving User Input..."
    '1.Check if there is existing save. If yes, clear existing data. If no, create a new save
    If DsSys.isPropGrpExist(propGrpName) Then
        'Clear Existing Data
        DsSys.ClearPropGrpVal propGrpName
    Else
        'Create new save
        DsSys.CreateCustomPropGrp propGrpName, "wsName", _
                                                "isBoldedRows", "isPrintPDF", "isIncludePrefix"

    End If

    '2. Write Data
    DsSys.prop(propGrpName, "wsName") = sumWS.Name
    DsSys.prop(propGrpName, "isBoldedRows") = isBoldedOnly
    DsSys.prop(propGrpName, "isPrintPDF") = isOutputPDF
    DsSys.prop(propGrpName, "isIncludePrefix") = isIncludePrefix
End Function

Private Function LoadUserInput(cbIsBoldedOnly As msForms.checkbox, _
                                cbIsOutputPDF As msForms.checkbox, cbIsIncludePrefix As msForms.checkbox) As Integer
    Dim propGrpName As String
    Dim ret As Integer
    
    propGrpName = sumWS.Name & mOperName
    '1.Check if there is existing save. If yes, try loading the data
    If Not DsSys.isPropGrpExist(propGrpName) Then
        g_log.WriteLogInDetailMode "Cannot find the propGrpName in Data_System Sheet"
        ret = -1
        GoTo ExitFunc
    End If
    
    cbIsBoldedOnly.value = DsSys.prop(propGrpName, "isBoldedRows")
    cbIsOutputPDF.value = DsSys.prop(propGrpName, "isPrintPDF")
    cbIsIncludePrefix.value = DsSys.prop(propGrpName, "isIncludePrefix")

ExitFunc:
    LoadUserInput = ret
End Function

Private Function ReadSummaryDataToDF() As Long
    'Read the data columns by columns.
    Dim heads() As String, rowTags() As String
    Dim data As Variant
    Dim col_heads() As Long, rows() As Long 'an array represent the column number and the row number of the data in the worksheet
    Dim i As Long, ret As Long
    
    'Read worksheet to dataframe
    Set df_sum = New clsDataFrame
    df_sum.Init_ReadWorksheet sumWS, rRow:=fRow_summary - 1, lRow:=lRow_summary
    'console.Log df_sum.heads, "df_sum.heads"
    'console.Log df_sum.data("1", "1", True), "df_sum.data"
    If df_sum.CountRows = 0 Then GoTo ExitFunc
   
    'get the columns Num of all columns containing tags
    Exit Function
ExitFunc:
    ReadSummaryDataToDF = ret
End Function

Function ReadDesignWorksheetIOData() As Long
    Dim ws As Worksheet
    Dim refRow As Long
    Dim col As Long
    Dim i As Long
    Dim nonEmptyCells() As Range
    Dim designWorksheet As DesignWsIO
    
    g_log.WriteLog "Start reading design worksheets' Input/Output Data..."
    Set ws = wsInteract.setWorksheet("WSData", isSkipErr:=True)
    If ws Is Nothing Then
        StopWithHelp "The sheet WSData is missing, so the design cell addresses cannot be read.", _
            "Click Set Up Workbook on the Design Master 4.2 tab, then fill WSData. Row 1 holds each design sheet name. Column A of the header row must say rRow_tarWSData."
        GoTo ExitFunc
    End If
    
    ' Find all non-empty cells in the first row
    nonEmptyCells = wsInteract.FindNonEmptyCell(ws.rows(1))
    
    If Not genFuncs.isInitialised(nonEmptyCells) Then
        StopWithHelp "Row 1 of WSData has no design worksheet name.", _
            "In WSData row 1, type the design sheet name above its four columns, for example Cantilever Wall. Under it, put the input names and cell addresses, then the output names and cell addresses."
        GoTo ExitFunc
    End If
    
    ' Find the text 'rRow_tarWSData' in the first row
    refRow = wsInteract.getLocVar(ws, "rRow_tarWSData", False, isMustMatch:=False)
    If refRow = -1 Then
        StopWithHelp "WSData column A has no label rRow_tarWSData.", _
            "Find the WSData header row that says Design Input, Location, Design Output, Location. In column A of that row, type rRow_tarWSData. The input and output names must start on the next row."
        GoTo ExitFunc
    End If
    
    
    ' Loop through each non-empty cell found in the first row
    For i = LBound(nonEmptyCells) To UBound(nonEmptyCells)
        If Not designWorksheetsIO.Exists(nonEmptyCells(i).value) Then
            g_log.WriteLog "   Reading worksheet '" & nonEmptyCells(i).value & "' input/output data"
            Set designWorksheet = ReadSingleDesignWorksheetData(nonEmptyCells(i), refRow)
            
            designWorksheetsIO.Add designWorksheet.Name, designWorksheet
            'console.Log designWorksheet.WsInput, designWorksheet.Name & " INPUT"
            'console.Log designWorksheet.WsInput, designWorksheet.Name & " OUTPUT"
        Else
            g_log.RaiseWarning "Duplicate Design Worksheet in 'WSData'. Only the first sheet is considered.", duplicateDesignWorksheet 'Raise Warning
        End If
    Next i
    
    Exit Function
    
ExitFunc:
    ReadDesignWorksheetIOData = -1
End Function

Function ReadSingleDesignWorksheetData(refCell As Range, refRow As Long) As DesignWsIO
    Dim ws As Worksheet
    Dim rCol As Long
    Dim fRow As Long, lRow As Long
    Dim key As String
    Dim value As String
    Dim designObject As DesignWsIO
    Dim ret As String
    Dim tempStr As String
    Dim i As Long
    Set ws = refCell.Parent
    rCol = refCell.column
    
    ' Create a new DesignWsIO object using refCell's value as name
    Set designObject = New DesignWsIO
    designObject.Initialize refCell.value
    
    ' Read and set Input values
    fRow = refRow + 1
    lRow = wsInteract.FindLastRow(refRow, rCol, ws)
    For i = fRow To lRow

        key = ws.Cells(i, rCol).value
        value = CellAddressText(ws.Cells(i, rCol + 1))
        
        If value = vbNullString Then GoTo NextIteration1
        tempStr = vbNullString
        value = wsInteract.LocalCellAddress(value, tempStr)
        If value = vbNullString Then
            g_log.RaiseWarning "Cell Address invalid. Worksheet Name: " & designObject.Name & ". Input: " & key & ".", InvalidAddress
            NoteProblem "Input '" & key & "' on '" & designObject.Name & "' has an address that is not a cell (" & CellAddressText(ws.Cells(i, rCol + 1)) & ").", _
                "In WSData, next to '" & key & "', type one cell such as H11, or use =CELL(""address"", " & designObject.Name & "!H11). A range is not accepted."
            GoTo NextIteration1
        End If
        If Not tempStr = vbNullString And StrComp(tempStr, designObject.Name, vbTextCompare) <> 0 Then
            g_log.RaiseWarning "Cell Address invalid: Worksheet Name Not Match. Worksheet Name: " & designObject.Name & ". Input: " & key & ".", InvalidAddress
            NoteProblem "Input '" & key & "' points at sheet '" & tempStr & "', but this WSData block is for '" & designObject.Name & "'.", _
                "Point the address at a cell on '" & designObject.Name & "', or change the name in WSData row 1 so it matches the sheet tab."
            GoTo NextIteration1
        End If
        
        ret = designObject.AddInput(key, value)
        If Not ret = 0 Then g_log.RaiseWarning "Duplicate Input Name. Worksheet Name: " & designObject.Name & ". Input: " & key & ".", DuplicateIOTagName
        g_log.WriteLog "   Input: '" & key & "' address sucessfully read"
        
NextIteration1:
        
    Next i
    
    ' Read and set Output values
    lRow = wsInteract.FindLastRow(refRow, rCol + 2, ws)
    For i = fRow To lRow
        key = ws.Cells(i, rCol + 2).value
        value = CellAddressText(ws.Cells(i, rCol + 3))
        
        If value = vbNullString Then GoTo NextIteration2
        
        tempStr = vbNullString
        value = wsInteract.LocalCellAddress(value, tempStr)
        If value = vbNullString Then
            g_log.RaiseWarning "Cell Address invalid. Worksheet Name: " & designObject.Name & ". Output: " & key & ".", InvalidAddress
            NoteProblem "Output '" & key & "' on '" & designObject.Name & "' has an address that is not a cell (" & CellAddressText(ws.Cells(i, rCol + 3)) & ").", _
                "In WSData, next to the output '" & key & "', type one cell such as K54, or use =CELL(""address"", " & designObject.Name & "!K54)."
            GoTo NextIteration2
        End If
        
        If Not tempStr = vbNullString And StrComp(tempStr, designObject.Name, vbTextCompare) <> 0 Then
            g_log.RaiseWarning "Cell Address invalid: Worksheet Name Not Match. Worksheet Name: " & designObject.Name & ". Input: " & key & ".", InvalidAddress
            NoteProblem "Output '" & key & "' points at sheet '" & tempStr & "', but this WSData block is for '" & designObject.Name & "'.", _
                "Point the address at a cell on '" & designObject.Name & "'."
            GoTo NextIteration2
        End If
        
        ret = designObject.AddOutput(key, value)
        If Not ret = 0 Then g_log.RaiseWarning "Duplicate Output Name. Worksheet Name: " & designObject.Name & ". Output: " & key & ".", DuplicateIOTagName
        g_log.WriteLog "   Output: '" & key & "' address sucessfully read"
NextIteration2:
    Next i
    
    Set ReadSingleDesignWorksheetData = designObject
End Function

Private Function FormColumnTags() As Integer
    Dim ws As Worksheet
    Dim colTag As SummaryWsColTags
    Dim nonEmptyCells() As Range, cell As Variant
        
    Set ws = sumWS
    nonEmptyCells = wsInteract.FindNonEmptyCell(ws.rows(1))
    
    For Each cell In nonEmptyCells
        Set colTag = New SummaryWsColTags
        colNum = cell.column
        
        ' Initialize the object with name and column number
        colTag.Initialize CStr(cell.value), colNum
        
        ' Check if the cell value contains "targetWS"
        If InStr(1, cell.value, "targetWS", vbTextCompare) > 0 Then
            colTag.isTargetWsTag = True
            If Not targetWsTags.Exists(colTag.Name) Then targetWsTags.Add colTag.Name, colTag
        Else
            colTag.isOutputTag = True
            If columnTags.Exists(colTag.Name) Then
                NoteProblem "Row 1 of '" & sumWS.Name & "' has more than one header named '" & colTag.Name & "'.", _
                    "Rename one of those headers. Put Data uses only the left-most column with that name."
            Else
                columnTags.Add colTag.Name, colTag
            End If
        End If
        colTag.colNumInDF = df_sum.columnNum(colTag.Name)
    Next
    Exit Function
End Function

Private Function IdentifyActiveRows() As Integer
    ReDim activeRows(1 To df_sum.CountRows)
    Dim i As Long
    Dim rCol As Long
    rCol = targetWsTags.Items()(0).colNumInWs
    If isBoldedOnly Then
        For i = 1 To UBound(activeRows)
            If sumWS.Cells(fRow_summary + i - 1, rCol).Font.Bold = True And sumWS.rows(fRow_summary + i - 1).height > 0 Then
                activeRows(i) = True
            End If
        Next i
    Else
        For i = 1 To UBound(activeRows)
            If sumWS.rows(fRow_summary + i - 1).height > 0 Then
                activeRows(i) = True
            End If
        Next i
    End If
    
End Function

'Private Function GetActiveTargetWS() As Integer
'
'End Function
Private Function ReadDesignGroupData() As Long
    Dim ws As Worksheet
    
    Set designWsGroups = CreateObject("Scripting.Dictionary")
    Set ws = designGroupWS
    If ws Is Nothing Then
        g_log.WriteLog "PROBLEM: This workbook has no sheet named DesignWsGroupData."
        g_log.WriteLog "HOW TO FIX: Single design sheets named in WSData row 1 still run. To use a group, insert a sheet named exactly DesignWsGroupData. Put rRow in column A. Put each group name in row 1. Under that name, list the design worksheet and map each WSData tag to a summary header. Use - as the summary tag to skip a field."
        Exit Function
    End If

    Dim refRow As Long
    Dim col As Long
    Dim i As Long
    Dim nonEmptyCells() As Range
    Dim designGroup As DesignWsGroup
    
    ' Find all non-empty cells in the first row
    g_log.WriteLog "Start reading design worksheets group Input/Output Data..."
    nonEmptyCells = wsInteract.FindNonEmptyCell(ws.rows(1))
    
    If Not genFuncs.isInitialised(nonEmptyCells) Then
        g_log.WriteLog "PROBLEM: DesignWsGroupData row 1 has no group name."
        g_log.WriteLog "HOW TO FIX: Type the group name in row 1, for example in B1. Do not reuse a design sheet name unless you also list that sheet's tags under the group. Put rRow in column A."
        Exit Function
    End If
    
    ' Find the text 'rRow' in the first row
    refRow = wsInteract.getLocVar(ws, "rRow", False, isMustMatch:=False)
    If refRow = -1 Then
        g_log.WriteLog "PROBLEM: DesignWsGroupData column A has no label rRow."
        g_log.WriteLog "HOW TO FIX: In column A, on the row above the first design-worksheet row, type rRow. The group names stay in row 1."
        Exit Function
    End If
    
    
    ' Loop through each non-empty cell found in the first row
    For i = LBound(nonEmptyCells) To UBound(nonEmptyCells)
        If Not designWsGroups.Exists(nonEmptyCells(i).value) Then
            g_log.WriteLog "   Reading worksheet group'" & nonEmptyCells(i).value & "' data"
            Set designGroup = ReadSingleDesignGroupData(nonEmptyCells(i), refRow)
            If designGroup Is Nothing Then
                'mTerminateMessageMain = "Check 'DesignWsGroupData' input! Some errors are found in the cells. The macro will be terminated."
                g_log.RaiseWarning "Fail to Read data of the design worksheet group '" & nonEmptyCells(i).value & "' Data. Record Skip.", unexpectedResult
                NoteProblem "The design group '" & nonEmptyCells(i).value & "' on DesignWsGroupData could not be read.", _
                    "Under that group name, the Design Ws IO Tag column must be text, not an error. The design worksheet name must match a name in WSData row 1."
                GoTo NextGroup
            End If
            
            designWsGroups.Add designGroup.Name, designGroup
            
        Else
            g_log.RaiseWarning "Duplicate Design Worksheet Group in 'DesignWsGroupData'. Only the first sheet is considered.", duplicateDesignWorksheet 'Raise Warning
            NoteProblem "DesignWsGroupData lists the group '" & nonEmptyCells(i).value & "' more than once.", _
                "Keep one block for that group name and delete the duplicate. Only the first block is used."
        End If
NextGroup:
    Next i
    Exit Function
ExitFunc:
    ReadDesignGroupData = -1
End Function

Function ReadSingleDesignGroupData(refCell As Range, refRow As Long) As DesignWsGroup
    Dim ws As Worksheet
    Dim rCol As Long
    Dim fRow As Long, lRow As Long, lRowSameGroup As Long
    Dim key As String
    Dim value As String
    Dim designGroup As DesignWsGroup
    Dim ret As Integer
    Dim i As Long, j As Long
    
    Set ws = refCell.Parent
    rCol = refCell.column
    
    ' Create a new DesignWsIO object using refCell's value as name
    Set designGroup = New DesignWsGroup
    designGroup.Initialize refCell.value
    
    'Save data in a design worksheet group
    fRow = refRow + 1
    lRow = wsInteract.FindLastNonEmptyCell(ws.Columns(rCol)).row
    
    Dim wsName As String, designIOtag As String, summaryTag As String
    Dim isDefaultInput As Boolean, defaultInput As Variant
    Dim tempCellVal As Variant
    Dim tagsRelation As TagsRelationship
    For i = fRow To lRow
    
        If i = lRow Then
            lRowSameGroup = wsInteract.FindLastRow(i, rCol + 2, ws)
        Else
            lRowSameGroup = wsInteract.FindNextNonEmptyCell(ws.Cells(i, rCol)).row - 1
        End If
        
        Set tagsRelation = New TagsRelationship
        
        wsName = ws.Cells(i, rCol)
        If Not designWorksheetsIO.Exists(wsName) Then GoTo NextIteration
        
        g_log.WriteLog "      Reading worksheet '" & wsName & "' data"
        tagsRelation.Name = wsName
        tagsRelation.isPrint = ws.Cells(i, rCol + 1)
        
        'Save tag relation data of a worksheet in a design worksheet group
        For j = i To lRowSameGroup
            If VarType(ws.Cells(j, rCol + 2)) = vbError Then Exit Function
                
            designIOtag = ws.Cells(j, rCol + 2)
            summaryTag = ws.Cells(j, rCol + 3)
            tempCellVal = ws.Cells(j, rCol + 5)
            isDefaultInput = False
            If VarType(tempCellVal) = vbBoolean Then
                If tempCellVal Then isDefaultInput = True
            End If
            defaultInput = ws.Cells(j, rCol + 6)
            ret = tagsRelation.Add(designIOtag, summaryTag, isDefaultInput, defaultInput)
            
        Next j
        designGroup.AddTagsRelationship tagsRelation
        i = lRowSameGroup
NextIteration:
    Next i
    
    Set ReadSingleDesignGroupData = designGroup
End Function


Private Function TransferDataFromSummary() As Integer
    Dim i As Long, j As Long
    Dim targetWsTag As SummaryWsColTags, targetWs As DesignWsIO, wsName As String
    Dim designGroup As DesignWsGroup, tagsRelation As TagsRelationship
    Dim ret As Long, key As Variant
    Dim numRows As Long
    numRows = df_sum.CountRows
    For i = 1 To numRows
        If Not activeRows(i) Then GoTo NextIteration
        g_log.WriteLog "Current Row: " & (fRow_summary + i - 1)
        Application.StatusBar = "Transferring " & i & "/" & numRows & " rows of data"
        For Each key In targetWsTags
            Set targetWsTag = targetWsTags(key)
            wsName = CStr(df_sum.idata(i, targetWsTag.colNumInDF))
            'Check if worksheets exists in WSData
            If wsName = vbNullString Or wsName = "-" Then GoTo NextWorksheet
            countTotal = countTotal + 1
            
            If (Not designWorksheetsIO.Exists(wsName)) And (Not designWsGroups.Exists(wsName)) Then
                NoteProblem "Row " & (fRow_summary + i - 1) & " points at '" & wsName & "', which is not a design sheet or a design group.", _
                    "Either type that name in WSData row 1 and list its inputs and outputs, or add a group with that name on DesignWsGroupData. The name must match the sheet tab when it is a single design sheet."
                GoTo NextWorksheet
            End If
            
            'transfer data to worksheet
            If designWsGroups.Exists(wsName) Then
                g_log.WriteLog "  Design Worksheets Group: '" & wsName & "'."
                Set designGroup = designWsGroups(wsName)
                If designGroup.TagsRelationships.count = 0 Then
                    NoteProblem "Row " & (fRow_summary + i - 1) & " uses '" & wsName & "', and DesignWsGroupData has a group with that name, but the group lists no design worksheets.", _
                        "Under '" & wsName & "' on DesignWsGroupData, add the design worksheet name, whether to print, each WSData tag, and the matching summary header. Use - as the summary tag to skip a field. If '" & wsName & "' should run as one sheet from WSData, rename the group so it is not the same as the targetWS value."
                    GoTo NextWorksheet
                End If
                Dim groupOk As Boolean
                groupOk = True
                For Each tagsRelation In designGroup.TagsRelationships
                    g_log.WriteLog "    Design Worksheets: '" & tagsRelation.Name & "'."
                    Set targetWs = designWorksheetsIO(tagsRelation.Name)
                    ret = TransferSingleDesignWorksheetData(targetWs, i, tagsRelation)
                    If Not ret = 0 Then groupOk = False
                Next
                If groupOk Then countSucessful = countSucessful + 1
                GoTo NextWorksheet
            End If
            
            If designWorksheetsIO.Exists(wsName) Then
                g_log.WriteLog "  Design Worksheet: '" & wsName & "'."
                Set targetWs = designWorksheetsIO(wsName)
                ret = TransferSingleDesignWorksheetData(targetWs, i)
                If ret = 0 Then countSucessful = countSucessful + 1
                GoTo NextWorksheet
            End If
            

NextWorksheet:
        Next key
NextIteration:
    Next i
End Function

Private Function TransferSingleDesignWorksheetData(targetWsIO As DesignWsIO, dfRowNum As Long, _
                                                Optional tagsRelation As TagsRelationship) As Integer
    Dim WsInputs As Object, WsOutputs As Object
    Dim key As Variant
    Dim targetWs As Worksheet
    Dim tag_Ws As String, tag_Summary As String
    Dim val As Variant
    Set WsInputs = targetWsIO.WsInput
    Set WsOutputs = targetWsIO.WsOutput
    
    Set targetWs = wsInteract.setWorksheet(targetWsIO.Name, isSkipErr:=True)
    If targetWs Is Nothing Then GoTo ExitFunc:
    startTime_WriteData = Timer
    For Each key In WsInputs.keys
        tag_Ws = key
        
        'assign default value if tagsRelation's default input is used, otherwise use the value in
        If Not tagsRelation Is Nothing Then
            If Not tagsRelation.tagRelation.Exists(key) Then
                NoteProblem "The design group has no row for input '" & key & "' on '" & targetWsIO.Name & "'.", _
                    "On DesignWsGroupData, under that worksheet, add a row whose Design Ws IO Tag is '" & key & "'. Set Summary Tag to the summary header, or to - to leave the design cell unchanged."
                GoTo NextKey
            End If
            If tagsRelation.isDefaultInput(key) Then
                val = tagsRelation.defaultInput(key)
                g_log.WriteLog "     Input Tag: '" & key & "'; default value: " & SafeText(val)
                TryWriteInput targetWs, CStr(WsInputs(tag_Ws)), val, CStr(key)
                GoTo NextKey
            End If
            tag_Summary = tagsRelation.tagRelation(key)
        Else
            tag_Summary = key
        End If
        
        'move data from dataframe to worksheet
        If columnTags.Exists(tag_Summary) Then
        
            val = df_sum.idata(dfRowNum, columnTags(tag_Summary).colNumInDF)
            g_log.WriteLog "     Input Tag: '" & key & ":" & tag_Summary & "'; value: " & SafeText(val)
            If Not TryWriteInput(targetWs, CStr(WsInputs(tag_Ws)), val, CStr(key)) Then GoTo NextKey
        Else
            If Not tag_Summary = "-" Then
                NoteProblem "Input '" & key & "' looks for summary header '" & tag_Summary & "', but row 1 of '" & sumWS.Name & "' does not have that header.", _
                    "Add that header in row 1, or on DesignWsGroupData set the Summary Tag for '" & key & "' to - if this input should be left unchanged."
            End If
        End If
NextKey:
    Next key
    endTime_WriteData = Timer
    totalTime_WriteData = totalTime_WriteData + endTime_WriteData - startTime_WriteData
    
    startTime_Cal = Timer
    targetWs.Calculate
    endTime_Cal = Timer
    totalTime_Cal = totalTime_Cal + endTime_Cal - startTime_Cal
    
    startTime_ReadData = Timer
    For Each key In WsOutputs.keys
        tag_Ws = key
        If tagsRelation Is Nothing Then
            tag_Summary = key
        ElseIf Not tagsRelation.tagRelation.Exists(key) Then
            NoteProblem "The design group has no row for output '" & key & "' on '" & targetWsIO.Name & "'.", _
                "On DesignWsGroupData, add a row whose Design Ws IO Tag is '" & key & "' and whose Summary Tag is the summary header that should receive this result, or - to skip it."
            GoTo NextOutput
        Else
            tag_Summary = tagsRelation.tagRelation(key)
        End If
        If columnTags.Exists(tag_Summary) Then
            If Not TryReadOutput(targetWs, CStr(WsOutputs(tag_Ws)), CStr(key), val) Then GoTo NextOutput
            g_log.WriteLog "     Output Tag: '" & key & ":" & tag_Summary & "'; value: " & SafeText(val)
            df_sum.idata(dfRowNum, columnTags(tag_Summary).colNumInDF) = val
            If Not activeOutputCols.Exists(tag_Summary) Then
                activeOutputCols.Add tag_Summary, columnTags(tag_Summary)
            End If
        Else
            If Not tag_Summary = "-" Then
                NoteProblem "Output '" & key & "' looks for summary header '" & tag_Summary & "', but row 1 of '" & sumWS.Name & "' does not have that header.", _
                    "Add a row 1 header with that exact name so the result can be written back, or set the Summary Tag to - on DesignWsGroupData to skip it."
            End If
        End If
NextOutput:
    Next key
    
    endTime_ReadData = Timer
    totalTime_ReadData = totalTime_ReadData + endTime_ReadData - startTime_ReadData
    
    Dim pdfName As String
    If isOutputPDF Then
        If Not tagsRelation Is Nothing Then
            If Not tagsRelation.isPrint Then
                Exit Function
            End If
        End If
        Dim ret2 As Integer
        strCount = VBA.Format(countPDF, "00")
        If isIncludePrefix Then
            pdfName = targetWs.Name & "-" & strCount
        Else
            pdfName = strCount
        End If
        g_log.WriteLog "     Try printing PDF: '" & pdfName
        ret2 = Create_PDF(targetWs, myFilePath, pdfName)
        If ret2 = 0 Then
            g_log.WriteLog "     Print PDF successful."
        Else
            g_log.RaiseWarning "      Could not create PDF file! Record Skipped. Please check file name", failToCreatePDF
        End If
        countPDF = countPDF + 1
    End If
    
    Exit Function
ExitFunc:
    TransferSingleDesignWorksheetData = -1
    g_log.RaiseWarning "   No Worksheet '" & targetWsIO.Name & "' is Found in the workbook. Skip this worksheet.", NoWorksheetFoundInWorkbook
    NoteProblem "The design sheet '" & targetWsIO.Name & "' is listed in WSData but there is no sheet with that tab name.", _
        "Rename the sheet tab to '" & targetWsIO.Name & "', or change the name in WSData row 1 and in the summary targetWS column so they all match."
End Function

Private Function CellAddressText(ByVal cell As Range) As String
    If cell Is Nothing Then Exit Function
    If IsError(cell.value) Then
        CellAddressText = "(Excel error)"
        Exit Function
    End If
    If IsEmpty(cell.value) Or IsNull(cell.value) Then Exit Function
    CellAddressText = CStr(cell.value)
End Function

Private Function SafeText(ByVal v As Variant) As String
    If IsError(v) Then
        SafeText = "(Excel error)"
    ElseIf IsEmpty(v) Or IsNull(v) Then
        SafeText = "(blank)"
    Else
        SafeText = CStr(v)
    End If
End Function

Private Function TryWriteInput(ByVal ws As Worksheet, ByVal addr As String, ByVal val As Variant, ByVal tagName As String) As Boolean
    On Error GoTo Fail
    ws.Range(addr).value = val
    TryWriteInput = True
    Exit Function
Fail:
    NoteProblem "Could not write input '" & tagName & "' into " & ws.Name & "!" & addr & ". Excel said: " & Err.Description, _
        "In WSData, the address for '" & tagName & "' must be one unlocked cell on " & ws.Name & ". If the sheet is protected, unprotect it. Then run Put Data again."
    TryWriteInput = False
End Function

Private Function TryReadOutput(ByVal ws As Worksheet, ByVal addr As String, ByVal tagName As String, ByRef outVal As Variant) As Boolean
    On Error GoTo Fail
    outVal = ws.Range(addr).value
    On Error GoTo 0
    If IsError(outVal) Then
        NoteProblem "Output '" & tagName & "' on " & ws.Name & "!" & addr & " is an Excel error.", _
            "Open " & ws.Name & ", select " & addr & ", and fix the formula (#REF!, #DIV/0!, #N/A, or #VALUE!). This output is skipped. Other outputs are still written back."
        TryReadOutput = False
        Exit Function
    End If
    TryReadOutput = True
    Exit Function
Fail:
    NoteProblem "Could not read output '" & tagName & "' from " & ws.Name & "!" & addr & ". Excel said: " & Err.Description, _
        "In WSData, the address next to output '" & tagName & "' must be one cell on " & ws.Name & ", such as K54. The sheet must not be protected."
    TryReadOutput = False
End Function

Private Function TransferDesignGroupData(designGroup As DesignWsGroup) As Integer
    Dim tagsRelation As TagsRelationship
    
    For Each tagsRelation In designGroup.TagsRelationships
        
    Next
    
End Function

Private Function WriteResultToSummary() As Long
    
    Dim key As Variant, tagObj As SummaryWsColTags
    Dim colWs As Long, colDf As Long
    For Each key In activeOutputCols
        Set tagObj = activeOutputCols(key)
        colDf = tagObj.colNumInDF
        colWs = tagObj.colNumInWs
        wsInteract.WriteArrToColumn df_sum.iColumn(colDf), fRow_summary, colWs, sumWS
    Next key
    
End Function
Private Function CreateSequenceArray(startNum As Long, endNum As Long, Optional arrBase As Long = 0) As Variant
    Dim arr() As Long, n As Long
    Dim i As Long, count As Long
    
    n = endNum - startNum + 1
    ReDim arr(arrBase To arrBase + n - 1)
    
    count = 0
    For i = arrBase To UBound(arr)
        arr(i) = startNum + count
        count = count + 1
    Next i
    
    CreateSequenceArray = arr
End Function
Private Function Create_PDF(myWS As Worksheet, myFilePath As String, myFileName As String) As Integer
    
    Dim strFile As String
    strFile = myFilePath & "\" & myFileName

        myWS.ExportAsFixedFormat _
            Type:=xlTypePDF, _
            fileName:=strFile, _
            Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, _
            OpenAfterPublish:=False
    
    Exit Function
    
ErrHandler:
    
    Create_PDF = -1
End Function

Private Sub DisplayTimeUsed()
    Debug.Print "Time taken for All Initialization: " & Format(totalTime_Initialize, "0.00") & " seconds"
    Debug.Print "Time taken for ReadSummaryDataToDF: " & Format(totalTime_ReadSummaryDataToDF, "0.00") & " seconds"
    Debug.Print "Time taken for ReadDesignWorksheetIOData: " & Format(totalTime_ReadDesignWorksheetIOData, "0.00") & " seconds"
    Debug.Print "Time taken for ReadDesignGroupData: " & Format(totalTime_ReadDesignGroupData, "0.00") & " seconds"
    Debug.Print "Time taken for FormColumnTags: " & Format(totalTime_FormColumnTags, "0.00") & " seconds"
    Debug.Print "Time taken for IdentifyActiveRows: " & Format(totalTime_IdentifyActiveRows, "0.00") & " seconds"
    Debug.Print "Time taken for All Transfer: " & Format(totalTime_TransferData, "0.00") & " seconds"
    Debug.Print "Time taken for Writing Data to Design Worksheets: " & Format(totalTime_WriteData, "0.00") & " seconds"
    Debug.Print "Time taken for Calculation of Design Worksheets: " & Format(totalTime_Cal, "0.00") & " seconds"
    Debug.Print "Time taken for Reading Data From Design Worksheets: " & Format(totalTime_ReadData, "0.00") & " seconds"
    Debug.Print "Sum of Above for Checking " & Format(totalTime_WriteData + totalTime_Cal + totalTime_ReadData, "0.00") & " seconds"
    
End Sub



