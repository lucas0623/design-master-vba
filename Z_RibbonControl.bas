Attribute VB_Name = "Z_RibbonControl"
'@Folder("Module")

'********************************************************
'Arthor: Lucas LEUNG
'Update Log
'Aug 2023 - Initial
'*******************************************************

Public g_log As New clsLog, isDetailMode As Boolean
Public gExplainSilent As Boolean
Public gInLogInit As Boolean
Public gLastExplain As String
Public gPresetRange As String
Public Const DM_VERSION As String = "4.2.1"
Public Const DM_UPDATE_DATE As String = "4 Dec 2026"
Public Const DM_UPDATED_BY As String = "Kinen Ma"
Private ds_sys As New DataSheetSystem

'The workbook the user is working in. Never the add-in file itself, so one
'add-in can run against every open spreadsheet.
Public Function DM_HostWorkbook() As Workbook
    Dim wb As Workbook
    On Error Resume Next
    Set wb = ActiveWorkbook
    On Error GoTo 0
    If IsDesignWorkbook(wb) Then
        Set DM_HostWorkbook = wb
        Exit Function
    End If
    'ActiveWorkbook can be the add-in. Use the workbook that owns the active window.
    'Do not guess the first open file: several design spreadsheets may be open.
    Set wb = Nothing
    On Error Resume Next
    If Not Application.ActiveWindow Is Nothing Then Set wb = Application.ActiveWindow.Parent
    Err.Clear
    On Error GoTo 0
    If IsDesignWorkbook(wb) Then Set DM_HostWorkbook = wb
End Function

Private Function IsDesignWorkbook(ByVal wb As Workbook) As Boolean
    If wb Is Nothing Then Exit Function
    On Error Resume Next
    If wb.IsAddin Then Exit Function
    If StrComp(wb.FullName, ThisWorkbook.FullName, vbTextCompare) = 0 Then Exit Function
    If wb.Windows.count = 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0
    IsDesignWorkbook = True
End Function

Public Sub ExplainToUser(ByVal problem As String, ByVal howToFix As String)
    gLastExplain = problem & vbCrLf & vbCrLf & "How to fix:" & vbCrLf & howToFix
    If Not gInLogInit Then
        On Error Resume Next
        g_log.WriteLog "PROBLEM: " & problem
        g_log.WriteLog "HOW TO FIX: " & howToFix
        Err.Clear
        On Error GoTo 0
    End If
    If gExplainSilent Then Exit Sub
    MsgBox gLastExplain, vbExclamation, "Design Master " & DM_VERSION
End Sub

'The older Design Master add-in also has ProcessRibbon_DM. This name belongs only to 4.2,
'so the Design Master 4.2 ribbon cannot open the v4.1.7 version dialog.
Public Sub ProcessRibbon_DM421(Control As IRibbonControl)
    ProcessRibbon_DM Control
End Sub

Public Sub ProcessRibbon_DM(Control As IRibbonControl)

    On Error GoTo ErrHandler

    Dim host As Workbook
    Dim infoOnly As Boolean
    infoOnly = (Control.ID = "btn_viewLog" Or Control.ID = "btn_documentation" Or Control.ID = "btn_version" Or Control.ID = "btn_updates")

    Set host = DM_HostWorkbook()
    If host Is Nothing Then
        If Not infoOnly Then
            Application.ScreenUpdating = True
            Application.Calculation = xlAutomatic
            ExplainToUser "Design Master needs a spreadsheet open.", _
                "Open the design spreadsheet and click one of its sheet tabs, then use the Design Master 4.2 ribbon again. The same add-in works on every spreadsheet, including .xlsx files. It does not attach itself to one file."
            Exit Sub
        End If
    ElseIf Not infoOnly Then
        If ActiveWorkbook Is Nothing Then
            host.Activate
        ElseIf StrComp(ActiveWorkbook.FullName, host.FullName, vbTextCompare) <> 0 Then
            host.Activate
        End If
        Set ds_sys = New DataSheetSystem
        Set g_log = New clsLog
    End If

    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    
    If Not infoOnly Then
        If Not ds_sys.isInitialized Then CreateSystemSheet
    End If
    'isDetailMode = ds_sys.prop("ImportLog", "isDetailMode")
    'isDetailMode = True
    
    Select Case Control.ID
        'call different macro based on button name pressed
        Case "btn_SetupWorkbook"
            InitializeWorkbook
            
        Case "btn_CreateSummaryEmpty": CreateNewSummary 1
        Case "btn_CreateSummaryGeneral": CreateNewSummary 2
        Case "btn_CreateSummarySteelMember": CreateNewSummary 3
        Case "btn_CreateSummarySteelConnection": CreateNewSummary 4
        Case "btn_CreateSummaryRC": CreateNewSummary 5
        'Import SAP
        
        Case "btn_ImportSAPDataAndDelete"
            ImportAndDelete SAPv17
        Case "btn_ImportSAPDataOnly"
            ImportOnly SAPv17

        'Import GSA
        Case "btn_ImportGSADataAndDelete"
            ImportAndDelete gsa
        Case "btn_ImportGSADataOnly"
            ImportOnly gsa

        'Case "btn_ShowMember"

        Case "btn_ExtractFrame_ExtremeCases"
            ExtractFrameForce_Correspondence

        Case "btn_ExtractConnAllNodeAndLc": ExtractConnForceAllNodesAndLC
        Case "btn_ExtractConnByCorrespondence": ExtractConnForceCorrespondence
        
        'Process Data
        Case "btn_ProcessData"
            ProcessData

        Case "btn_GetIdentifiedConnectionData": GetIdentifiedConnectionType
        Case "btn_MapConn": MatchConnection
        
        
        Case "btn_SummaryToDS"
            TransferDataFromSummary
        
        Case "btn_BoldMax": BoldMaxRow
        Case "btn_AddBotBorder": AddBottomBorderToSameGrp
        Case "btn_AddBotBorderAtPageBreak": AddBottomBorderAtPageBreak
        Case "btn_SetupFooter": SetupFooter
        Case "btn_ClrBotBorder": ClearBottomBorder
        Case "btn_ClrRightBorder": ClearRightBorder
        
        Case "btn_ViewTag_DataExtraction": ViewExtractionTag
        Case "btn_ViewTag_DesignWS": ViewDesignWorksheetTag
        Case "btn_ViewWorkbookStatus": ViewWorkbookStatus
            

        Case "btn_ClearWsData"
            ClearAllDataSheets

        Case "btn_ClearAllCharts"

        'Info
        Case "btn_viewLog"
            DisplayLog
        Case "btn_documentation"
            ShowDocumentation
        Case "btn_version"
            ShowVersion
        Case "btn_updates"
            ShowUpdates
    End Select


    Application.ScreenUpdating = True
    Application.Calculation = xlAutomatic
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlAutomatic
    Application.StatusBar = False
    ExplainToUser "Design Master stopped because Excel reported: " & Err.Description & " (" & Err.Number & ").", _
        "Use Design Master 4.2 > View Log and read the last PROBLEM line." & vbCrLf & _
        "If a sheet, header, or cell is named, correct that item. Sheet names must match the tab. Cell addresses in WSData must be a single cell such as K54, or a CELL(""address"", Sheet!K54) formula." & vbCrLf & _
        "Then run the command again. The command runs on the spreadsheet in front of you."
    On Error Resume Next
    g_log.CloseFile
End Sub

Private Sub CreateSystemSheet()
    Dim oper As New InitializeWorkbook
    oper.InitializeDataSystem "Data_System"
End Sub

Private Sub InitializeWorkbook()
    Dim oper As New InitializeWorkbook
    oper.Main
End Sub


Private Sub CreateNewSummary(index As Integer)
    Dim oper As New CreateNewSummary
    Select Case index
        Case 1: oper.CreateEmptySummary
        Case 2: oper.CreateForGeneralPurpose
        Case 3: oper.CreateForSteelMember
        Case 4: oper.CreateForSteelConnection
        Case 5: oper.CreateForRC
    End Select
End Sub


Private Sub SetupFooter()
    Dim oper As New FormattingTools
    oper.SetFooter
End Sub

Private Sub AddBottomBorderAtPageBreak()
    Dim oper As New FormattingTools
    oper.AddThickBottomLineAtPageBreak
End Sub

Private Sub BoldMaxRow()
    Dim oper As New FormattingTools
    oper.BoldMaxOfSameGroup
End Sub

Private Sub AddBottomBorderToSameGrp()
    Dim oper As New FormattingTools
    oper.AddBorder_Hori
End Sub

Private Sub ClearRightBorder()
    Dim oper As New FormattingTools
    oper.ClearBorder_Right
End Sub

Private Sub ClearBottomBorder()
    Dim oper As New FormattingTools
    oper.ClearBorder_Hori
End Sub


Private Sub ImportAndDelete(dataformat As SourceDataFormat)
    g_log.CreateNewFile isDetailMode
    Dim oper As ImportData, ret As Integer
    Set oper = New ImportData
    oper.Initialize g_log
    ret = oper.Main(dataformat, True)
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile
End Sub

Private Sub ImportOnly(dataformat As SourceDataFormat)
    g_log.CreateNewFile isDetailMode
    Dim oper As ImportData, ret As Integer
    Set oper = New ImportData
    oper.Initialize g_log
    ret = oper.Main(dataformat, False)
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile
End Sub

Private Sub ExtractFrameForce_Correspondence()
    g_log.CreateNewFile isDetailMode
    Dim oper As ExtractFrmForce, ret As Integer
    Set oper = New ExtractFrmForce
    ret = oper.Main(ByExtremeCases)
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile True
End Sub

Private Sub ExtractFrameForce_WholeMember()
    g_log.CreateNewFile isDetailMode
    Dim oper As ExtractFrmForce, ret As Integer
    Set oper = New ExtractFrmForce
    ret = oper.Main(ByMemberPos)
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile True
End Sub

Private Sub ExtractFrameForce_WholeMemberForGraph()
    g_log.CreateNewFile isDetailMode
    Dim oper As ExtractFrmForce, ret As Integer
    Set oper = New ExtractFrmForce
    ret = oper.Main(ByMemberForGraph)
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile True
End Sub


Public Sub ProcessData()
    g_log.CreateNewFile isDetailMode
    Dim oper As Object, ret As Integer

    Set oper = New OperProcessData
    ret = oper.Main
    If Not ret = 0 Then GoTo ExitSub

ExitSub:
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile True
End Sub

Public Sub JointIdentification()
    'Set g_log = New clsLog
    'Set ds_sys = New DataSheetSystem
    g_log.CreateNewFile isDetailMode
    Dim oper As IdentifyJointInModel, ret As Integer
    Set oper = New IdentifyJointInModel
    ret = oper.Main
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile True
    
End Sub

Private Sub GetIdentifiedConnectionType()
    'Set g_log = New clsLog
    'Set ds_sys = New DataSheetSystem
    g_log.CreateNewFile isDetailMode
    Dim oper As GetModelConnectionType, ret As Integer
    Set oper = New GetModelConnectionType
    ret = oper.Main
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile True
    
End Sub

Private Sub MatchConnection()
    'Set g_log = New clsLog
    'Set ds_sys = New DataSheetSystem
    g_log.CreateNewFile isDetailMode
    Dim oper As MapConnection, ret As Integer
    Set oper = New MapConnection
    ret = oper.Main
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile True
End Sub

Private Sub ExtractConnForceAllNodesAndLC()
    g_log.CreateNewFile isDetailMode
    Dim oper As ExtractConnForce, ret As Integer
    Set oper = New ExtractConnForce
    ret = oper.Main(EachNodeAllForces)
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile
End Sub

Private Sub ExtractConnForceCorrespondence()
    g_log.CreateNewFile isDetailMode
    Dim oper As ExtractConnForce, ret As Integer
    Set oper = New ExtractConnForce
    ret = oper.Main(CorrespondeceCases)
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile
End Sub

Private Sub TransferDataFromSummary()
    
    g_log.CreateNewFile isDetailMode
    Dim oper As SummaryToWS, ret As Integer
    Set oper = New SummaryToWS
    ret = oper.Main
    
    If ret = 0 Then
        AnnounceComplete additionalStr:=oper.CompleteMessageAddition
    Else
        AnnounceTerminate defaultStr:=oper.TerminateMessageMain
    End If
    g_log.CloseFile
End Sub

Private Sub ClearAllDataSheets()
    g_log.CreateNewFile isDetailMode
    Dim oper As DataSheetManager
    Set oper = New DataSheetManager
    oper.ClearAllData
    MsgBox "All imported data cleared."
    g_log.CloseFile
End Sub

Private Sub ViewWorkbookStatus()
    Dim oper As New ViewWorkbookStatus
    oper.ViewWorkbookStatus
End Sub

Private Sub ViewExtractionTag()
    Dim oper As ViewTag
    Set oper = New ViewTag
    oper.ViewExtractionTag
End Sub

Private Sub ViewDesignWorksheetTag()
    Dim oper As ViewTag
    Set oper = New ViewTag
    oper.ViewDesignWSTag
End Sub

Private Sub DisplayLog()
    g_log.DisplayLog
End Sub

Private Sub ShowVersion()
    Dim uf As UFInfo
    Set uf = New UFInfo
    uf.Initialize "v" & DM_VERSION, DM_UPDATE_DATE, DM_UPDATED_BY
    uf.Show
    Unload uf
End Sub

Private Sub ShowUpdates()
    Dim folderPath As String
    Dim filePath As String
    Dim fso As Object
    Dim textFile As Object
    Dim objShell As Object

    On Error GoTo Fail
    folderPath = Environ("LOCALAPPDATA") & "\DesignMasterAddin"
    filePath = folderPath & "\updates.html"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then fso.CreateFolder folderPath
    Set textFile = fso.CreateTextFile(filePath, True)
    textFile.Write UpdatesPageHtml()
    textFile.Close
    WriteUpdatesServerScript folderPath, filePath
    Set objShell = CreateObject("Wscript.Shell")
    objShell.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & folderPath & "\updates-server.ps1""", 0, False
    Exit Sub
Fail:
    ExplainToUser "Design Master could not open the updates page. Excel said: " & Err.Description, _
        "Check that you can save files under " & Environ("LOCALAPPDATA") & "\DesignMasterAddin and that a browser is installed. Then click Updates again."
End Sub

Private Sub WriteUpdatesServerScript(ByVal folderPath As String, ByVal htmlPath As String)
    Dim fso As Object
    Dim textFile As Object
    Dim script As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set textFile = fso.CreateTextFile(folderPath & "\updates-server.ps1", True)
    script = "param()" & vbCrLf
    script = script & "$htmlPath = '" & Replace(htmlPath, "'", "''") & "'" & vbCrLf
    script = script & "$port = 8765" & vbCrLf
    script = script & "try {" & vbCrLf
    script = script & "  $listener = New-Object System.Net.HttpListener" & vbCrLf
    script = script & "  $listener.Prefixes.Add(('http://127.0.0.1:{0}/' -f $port))" & vbCrLf
    script = script & "  $listener.Start()" & vbCrLf
    script = script & "  Start-Process ('http://127.0.0.1:{0}/' -f $port)" & vbCrLf
    script = script & "  $deadline = (Get-Date).AddSeconds(20)" & vbCrLf
    script = script & "  $bytes = [System.IO.File]::ReadAllBytes($htmlPath)" & vbCrLf
    script = script & "  $pages = 0" & vbCrLf
    script = script & "  while ((Get-Date) -lt $deadline -and $pages -lt 4) {" & vbCrLf
    script = script & "    $async = $listener.BeginGetContext($null, $null)" & vbCrLf
    script = script & "    if (-not $async.AsyncWaitHandle.WaitOne(1000)) { continue }" & vbCrLf
    script = script & "    $context = $listener.EndGetContext($async)" & vbCrLf
    script = script & "    if ($context.Request.Url.AbsolutePath -eq '/favicon.ico') {" & vbCrLf
    script = script & "      $context.Response.StatusCode = 404" & vbCrLf
    script = script & "      $context.Response.Close()" & vbCrLf
    script = script & "      continue" & vbCrLf
    script = script & "    }" & vbCrLf
    script = script & "    $context.Response.ContentType = 'text/html; charset=utf-8'" & vbCrLf
    script = script & "    $context.Response.ContentLength64 = $bytes.Length" & vbCrLf
    script = script & "    $context.Response.OutputStream.Write($bytes, 0, $bytes.Length)" & vbCrLf
    script = script & "    $context.Response.OutputStream.Close()" & vbCrLf
    script = script & "    $pages = $pages + 1" & vbCrLf
    script = script & "  }" & vbCrLf
    script = script & "  $listener.Stop()" & vbCrLf
    script = script & "  $listener.Close()" & vbCrLf
    script = script & "} catch {" & vbCrLf
    script = script & "  Start-Process -FilePath $htmlPath" & vbCrLf
    script = script & "}" & vbCrLf
    textFile.Write script
    textFile.Close
End Sub

Private Function UpdatesPageHtml() As String
    Dim html As String
    html = "<!DOCTYPE html><html lang=""en""><head><meta charset=""utf-8"">"
    html = html & "<title>Design Master updates from 4.2.0</title>"
    html = html & "<style>"
    html = html & "body{font-family:Segoe UI,Arial,sans-serif;margin:0;background:#f4f6f8;color:#1c2833;}"
    html = html & "header{background:#1f4e79;color:#fff;padding:28px 40px;}"
    html = html & "header p{margin:6px 0 0;opacity:.9;}"
    html = html & "main{max-width:860px;margin:24px auto 48px;padding:0 20px;}"
    html = html & "article{background:#fff;border:1px solid #d9e2ec;border-radius:8px;padding:8px 28px 20px;margin-bottom:18px;}"
    html = html & "h2{margin-bottom:0;}"
    html = html & ".meta{color:#52606d;margin-top:4px;}"
    html = html & "h3{margin-bottom:4px;color:#1f4e79;}"
    html = html & "li{margin:6px 0;}"
    html = html & "</style></head><body>"
    html = html & "<header><h1>Design Master updates</h1>"
    html = html & "<p>Changes from version 4.2.0 onwards. Ribbon tab: Design Master 4.2.</p></header><main>"

    html = html & "<article><h2>4.2.1</h2><p class=""meta"">Update date: " & DM_UPDATE_DATE & ". Updated by " & DM_UPDATED_BY & ".</p>"
    html = html & "<h3>Ribbon</h3><ul>"
    html = html & "<li><b>Version</b>, in the Info group, now shows Design Master v4.2.1, the update date, and Updated by " & DM_UPDATED_BY & ".</li>"
    html = html & "<li><b>Updates</b> was added to the Info group. It opens this page.</li>"
    html = html & "</ul><h3>Same add-in, any spreadsheet</h3><ul>"
    html = html & "<li>Set Up Workbook creates Data_System, WSData, and the other system sheets in the spreadsheet you are using. They are no longer anchored to the add-in file.</li>"
    html = html & "<li>Commands use the workbook in front of you. One installed add-in runs on every open spreadsheet, including another .xlsx, without a second copy of the add-in.</li>"
    html = html & "<li>WSData locations can be a cell such as K54, or a formula such as =CELL(&quot;address&quot;, I_H!K54). Excel includes the file name in that result. Design Master reads the sheet and the cell, and ignores the file name, so the same sheet still works after the file is copied or renamed.</li>"
    html = html & "</ul></article>"

    html = html & "<article><h2>4.2.0</h2><p class=""meta"">Update date: 4 Dec 2026. Updated by " & DM_UPDATED_BY & ".</p><ul>"
    html = html & "<li>When something fails, Design Master tells you the problem and how to fix it. The message title is the Design Master version. The same text is written to the log from <b>View Log</b>, under PROBLEM and HOW TO FIX.</li>"
    html = html & "<li>A bad cell, a missing header, or a missing sheet name does not throw a raw VBA error, and it does not stop the other rows when the run can continue.</li>"
    html = html & "<li>The ribbon tab for this add-in is <b>Design Master 4.2</b>.</li>"
    html = html & "</ul></article>"

    html = html & "</main></body></html>"
    UpdatesPageHtml = html
End Function

Private Sub ShowDocumentation()
    Dim objShell As Object
    Set objShell = CreateObject("Wscript.Shell")
    objShell.Run ("https://lucas0623.github.io/design-master-vba-doc/")
End Sub

Public Sub TerminateProcedure()
    g_log.CloseFile
    Application.ScreenUpdating = True
    Application.Calculation = xlAutomatic
    End
End Sub

Private Sub AnnounceComplete(Optional defaultStr As String, Optional additionalStr As String)
    'By default. first row = "Operation Completed without warning." or "Operation Completed With xxx warning(s). Please view log file."
    Dim outputMsg As String
    If gExplainSilent Then Exit Sub
    If defaultStr = vbNullString Then
        If g_log.numOfWarning = 0 Then
            outputMsg = "Operation Completed without warning."
        Else
            outputMsg = "Operation Completed With " & g_log.numOfWarning & " warning(s). Please view log file."
        End If
    End If
    
    If additionalStr = vbNullString Then
        MsgBox outputMsg
    Else
        MsgBox outputMsg & vbCrLf & additionalStr
    End If
End Sub

Private Sub AnnounceTerminate(Optional defaultStr As String = "Operation Terminated.")
    'By default. first row = "Operation Completed without warning." or "Operation Completed With xxx warning(s). Please view log file."
    If defaultStr = vbNullString Then Exit Sub
    gLastExplain = defaultStr
    If gExplainSilent Then Exit Sub
    MsgBox defaultStr, vbExclamation, "Design Master " & DM_VERSION
End Sub
Public Sub DM420_SaveMe()
ThisWorkbook.Save
End Sub
