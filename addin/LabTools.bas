Attribute VB_Name = "LabTools"
Option Explicit

' Lab Tools add-in: fills Gaussian energies into the active sheet by running run_from_excel.py.
' Settings (python_path, script_folder) come from config.json stored next to this add-in.

Private Const APP_NAME As String = "LabTools"
Private Const CONFIG_FILE As String = "config.json"
Private Const MSO_FOLDER_PICKER As Long = 4

Private Const MSO_FILE_PICKER As Long = 3

Private Const QS_ALLINPUT As Long = &H4FF
Private Const MWMO_INPUTAVAILABLE As Long = &H4

#If VBA7 Then
    Private Declare PtrSafe Function MsgWaitForMultipleObjectsEx Lib "user32" (ByVal nCount As Long, _
        pHandles As LongPtr, ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long, ByVal dwFlags As Long) As Long
#Else
    Private Declare Function MsgWaitForMultipleObjectsEx Lib "user32" (ByVal nCount As Long, _
        pHandles As Long, ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long, ByVal dwFlags As Long) As Long
#End If

' GaussView mode: Excel's events while it is on (Nothing = off), and the .log files of the last log folder searched.
Private gvEvents As LabToolsEvents
Private logIndex As Object          ' lowercase file name -> path (several paths joined by vbLf when the name repeats)
Private logIndexFolder As String
Private watchdogAt As Date          ' when GaussViewWatchdog runs next (0 = not waiting)
Private Const WATCHDOG_SECONDS As Long = 3

' ===== Ribbon callbacks (customUI14.xml) =====
Public Sub Ribbon_ExtractData(control As IRibbonControl)
    ExtractData
End Sub

Public Sub Ribbon_ChangeLogFolder(control As IRibbonControl)
    ChangeLogFolder
End Sub

Public Sub Ribbon_OpenLastReport(control As IRibbonControl)
    OpenLastReport
End Sub

Public Sub Ribbon_MakeOrcaInputs(control As IRibbonControl)
    MakeOrcaInputs
End Sub

Public Sub Ribbon_ChangeOrcaFolder(control As IRibbonControl)
    ChangeOrcaFolder
End Sub

Public Sub Ribbon_OpenOrcaReport(control As IRibbonControl)
    OpenOrcaReport
End Sub

Public Sub Ribbon_MakeApInputs(control As IRibbonControl)
    MakeApInputs
End Sub

Public Sub Ribbon_ExtractAp(control As IRibbonControl)
    ExtractAp
End Sub

Public Sub Ribbon_OpenApReport(control As IRibbonControl)
    OpenApReport
End Sub

Public Sub Ribbon_MakeSiTables(control As IRibbonControl)
    MakeSiTables
End Sub

Public Sub Ribbon_GaussViewMode(control As IRibbonControl, pressed As Boolean)
    SetGaussViewMode pressed
End Sub

' ===== Macros (also usable from the Quick Access Toolbar) =====
Public Sub ExtractData()
    Dim wb As Workbook
    If Not ReadyToRun(wb) Then Exit Sub

    Dim logFolder As String
    logFolder = GetLogFolder(wb)
    If logFolder = "" Then
        logFolder = PickLogFolder(wb)
        If logFolder = "" Then Exit Sub
    End If

    ' Only the sheet that is open gets filled.
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Select the worksheet you want to fill, then click Extract Data again.", vbExclamation, "Lab Tools"
        Exit Sub
    End If
    Dim sheetName As String
    sheetName = ActiveSheet.Name

    ' Paragraphs are one line each; the pop-up wraps them to its width.
    Dim target As Long
    target = Ask("Lab Tools - Extract Data", _
                 "Sheet: " & sheetName & vbCrLf & _
                 "Gaussian logs (and ORCA results) from: " & logFolder & vbCrLf & _
                 IIf(GetOrcaFolder(wb) = "", "", "ORCA results also from: " & GetOrcaFolder(wb) & vbCrLf) & _
                 "(Log Folder and ORCA Folder on the Lab Tools tab pick different ones.)" & vbCrLf & vbCrLf & _
                 "Only rows marked ""si"" or ""energy"" in column C are filled (""energy"" rows: Gaussian columns only, " & _
                 "nothing from ORCA), and file names in red are skipped. " & _
                 "Filled cells turn light green." & vbCrLf & vbCrLf & _
                 "Where should the data go?" & vbCrLf & vbCrLf & _
                 "Fill this workbook: the data is written into this file and it is saved. This cannot be undone. " & _
                 "The report for this sheet, " & Fso.GetFileName(SheetReportPath(wb.Path, sheetName)) & ", is replaced; " & _
                 "other sheets' reports are kept." & vbCrLf & vbCrLf & _
                 "Save a filled copy: a new folder " & Fso.GetBaseName(wb.Name) & "_extracted_" & Format(Now, "mmdd") & _
                 " is made next to this file, with the filled copy and its report. This workbook is not changed.", _
                 "Fill this workbook", "Save a filled copy")
    If target = 0 Then Exit Sub

    Dim answer As Long
    answer = Ask("Lab Tools - Extract Data", _
                 "Some cells may already contain values. What should happen to them?" & vbCrLf & vbCrLf & _
                 "Only fill empty cells (recommended): values already there are kept. Any that no longer match " & _
                 "their log are listed as OUT OF DATE in the report." & vbCrLf & vbCrLf & _
                 "Replace existing values: values and scaled formulas already in those cells are overwritten " & _
                 "with the numbers from the logs.", _
                 "Only fill empty cells", "Replace existing values")
    If answer = 0 Then Exit Sub

    Dim reactants As String
    If Not AskReactants(sheetName, reactants) Then Exit Sub

    RunExtraction wb, sheetName, logFolder, (answer = 2), True, (target = 1), reactants
End Sub

' Asks how many reactants the reaction has (2 unless changed) and the row number of each. DH (0 K) / DH (298 K) and the
' CCSD(T) DH (eV) are filled relative to the sum of those rows. Asked every run; the last answers for a sheet of this
' name (else the last answers anywhere) are suggested, so Enter keeps them. 0 reactants leaves the DH columns alone.
' Returns False for Cancel; reactants gets "6,10" (or "0").
Private Function AskReactants(sheetName As String, ByRef reactants As String) As Boolean
    Const REACTANTS_TITLE As String = "Lab Tools - Reactants"
    Dim saved As String, last() As String, count As String, n As Long, i As Long, row As String, suggested As String
    saved = GetSetting(APP_NAME, "Reactants", sheetName, GetSetting(APP_NAME, "Reactants", "(last)", ""))
    last = Split(saved, ",")
    If saved = "" Then
        suggested = "2"
    ElseIf saved = "0" Then
        suggested = "0"
    Else
        suggested = CStr(UBound(last) + 1)
    End If
    count = AskWholeNumber("How many reactants does this reaction have?" & vbCrLf & vbCrLf & _
                           "DH (0 K) and DH (298 K), and the CCSD(T) DH, are calculated relative to the sum of the " & _
                           "reactant rows. Type 0 to leave the DH columns as they are.", REACTANTS_TITLE, suggested, True)
    If count = "" Then Exit Function
    n = CLng(count)
    If n = 0 Then
        reactants = "0"
    Else
        reactants = ""
        For i = 1 To n
            suggested = ""
            If saved <> "0" And i - 1 <= UBound(last) Then suggested = last(i - 1)
            Do
                row = AskWholeNumber("Row number of reactant " & i & " of " & n & " on sheet '" & sheetName & "':", _
                                     REACTANTS_TITLE, suggested)
                If row = "" Then Exit Function
                If InStr("," & reactants & ",", "," & row & ",") = 0 Then Exit Do
                MsgBox "Row " & row & " is already one of the reactants. Type a different row.", vbExclamation, REACTANTS_TITLE
                suggested = ""
            Loop
            reactants = reactants & IIf(reactants = "", "", ",") & row
        Next
    End If
    SaveSetting APP_NAME, "Reactants", sheetName, reactants
    SaveSetting APP_NAME, "Reactants", "(last)", reactants
    AskReactants = True
End Function

' Writes <name>_orca.inp (ORCA DLPNO-CCSD(T) input) for the si rows of the active sheet, from their Gaussian logs.
' The processors (nprocs) and memory per processor (maxcore, MB) are asked each time; the last values are remembered.
' Only reads the workbook. Like the reference files, each input goes into an Orca folder (with an empty Orca\Output for
' ORCA's results) next to its log; if an ORCA folder was chosen (ChangeOrcaFolder), the log folder's subfolders are
' recreated there instead. Existing inputs are never replaced.
Public Sub MakeOrcaInputs()
    Dim wb As Workbook
    If Not ReadyToRun(wb) Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Select the worksheet whose rows need ORCA inputs, then click Make ORCA Inputs again.", vbExclamation, "Lab Tools"
        Exit Sub
    End If
    Dim logFolder As String
    logFolder = GetLogFolder(wb)
    If logFolder = "" Then
        logFolder = PickLogFolder(wb)
        If logFolder = "" Then Exit Sub
    End If
    Dim orcaFolder As String
    orcaFolder = GetOrcaFolder(wb)     ' "" = the default, an Orca folder next to each log
    Dim sheetName As String
    sheetName = ActiveSheet.Name

    If Ask("Lab Tools - Make ORCA Inputs", _
           "Sheet: " & sheetName & vbCrLf & _
           "Gaussian logs read from: " & logFolder & vbCrLf & _
           "ORCA inputs go to: " & OrcaDestination(orcaFolder) & vbCrLf & _
           "(Log Folder and ORCA Folder on the Lab Tools tab pick different ones.)" & vbCrLf & vbCrLf & _
           "An ORCA DLPNO-CCSD(T) input (<name>_orca.inp) is made for every row marked ""si"" in column C whose " & _
           "file name isn't red, from the last geometry of its Gaussian log. An Output folder for ORCA's results " & _
           "is made next to them." & vbCrLf & vbCrLf & _
           "Inputs that already exist are never replaced. Jobs that didn't finish normally or don't end on an " & _
           "optimized geometry are skipped, and so are rows marked ""energy"" (Gaussian only). " & _
           "The workbook is not changed.", _
           "Make ORCA inputs", , True) = 0 Then Exit Sub

    Dim nprocs As String, maxcore As String
    nprocs = AskWholeNumber("Number of processors for each ORCA job (the nprocs line):", "Lab Tools - ORCA processors", _
                            GetSetting(APP_NAME, "Orca", "NProcs", "50"))
    If nprocs = "" Then Exit Sub
    maxcore = AskWholeNumber("Memory per processor, in MB (the maxcore line):", "Lab Tools - ORCA memory", _
                             GetSetting(APP_NAME, "Orca", "MaxCore", "8000"))
    If maxcore = "" Then Exit Sub

    Dim pythonPath As String, scriptFolder As String
    If Not LoadConfig(pythonPath, scriptFolder, True) Then Exit Sub
    Dim script As String
    script = scriptFolder & "\make_orca_inputs.py"
    If Not Fso.FileExists(script) Then
        Notify "Cannot find " & script & vbCrLf & "Check script_folder in " & ConfigPath(), vbCritical, True
        Exit Sub
    End If

    Dim report As String
    report = OrcaReportPath(wb.Path, sheetName)
    On Error Resume Next
    If Fso.FileExists(report) Then Fso.DeleteFile report, True
    On Error GoTo 0
    Dim cmd As String, exitCode As Long, summary As String
    cmd = Q(WindowlessPython(pythonPath)) & " " & Q(script) & " --workbook " & Q(wb.FullName) & _
          " --sheet " & Q(sheetName) & " --logs " & Q(logFolder) & IIf(orcaFolder = "", "", " --orca-folder " & Q(orcaFolder)) & _
          " --nprocs " & nprocs & " --maxcore " & maxcore & " --report " & Q(report)
    exitCode = RunPython(cmd, report, summary, "Lab Tools: making ORCA input files from the Gaussian logs...")
    If exitCode = 0 Then
        SaveSetting APP_NAME, "Last", "OrcaReport", report
        SaveSetting APP_NAME, "Orca", "NProcs", nprocs
        SaveSetting APP_NAME, "Orca", "MaxCore", maxcore
        Notify summary & vbCrLf & "Report: " & report, vbInformation, True
    Else
        Notify "Make ORCA Inputs did not finish (exit code " & exitCode & ")." & vbCrLf & vbCrLf & summary, _
               vbExclamation, True
    End If
End Sub

' Asks for a positive whole number (or 0 with allowZero; Enter keeps the suggested value); returns it as text, or ""
' for Cancel.
Private Function AskWholeNumber(prompt As String, title As String, suggested As String, _
                                Optional allowZero As Boolean = False) As String
    Dim typed As String
    Do
        typed = Trim(InputBox(prompt, title, suggested))
        If typed = "" Then Exit Function
        If typed Like String(Len(typed), "#") Then
            If Len(typed) <= 9 Then
                If CLng(typed) > 0 Or (allowZero And CLng(typed) = 0) Then
                    AskWholeNumber = CStr(CLng(typed))
                    Exit Function
                End If
            End If
        End If
        MsgBox "Please type a whole number " & IIf(allowZero, "(0 or more)", "greater than 0") & _
               IIf(suggested = "", "", ", like " & suggested) & ".", vbExclamation, title
        suggested = typed
    Loop
End Function

' Shows the LabToolsAsk pop-up; returns 1 or 2 for the button clicked, 0 for Cancel.
' Without secondCaption it is a message with one button (plus Cancel when withCancel).
Private Function Ask(title As String, message As String, firstCaption As String, _
                     Optional secondCaption As String = "", Optional withCancel As Boolean = False) As Long
    Dim form As LabToolsAsk
    Set form = New LabToolsAsk
    form.Setup title, message, firstCaption, secondCaption, withCancel
    form.Show
    Ask = form.Choice
    Unload form
End Function

Public Sub ChangeLogFolder()
    Dim wb As Workbook
    If Not ReadyToRun(wb) Then Exit Sub
    Dim folder As String
    folder = PickLogFolder(wb, False)
    If folder <> "" Then
        MsgBox "Log folder for this workbook:" & vbCrLf & folder, vbInformation, "Lab Tools"
    End If
End Sub

Public Sub OpenLastReport()
    Dim filePath As String
    If Not ActiveWorkbook Is Nothing Then
        If ActiveWorkbook.Path <> "" Then
            ' Reports are <sheet>_report.txt next to the workbook (extract_report.txt in folders from older versions).
            If TypeName(ActiveSheet) = "Worksheet" Then filePath = SheetReportPath(ActiveWorkbook.Path, ActiveSheet.Name)
            If Not Fso.FileExists(filePath) Then filePath = ActiveWorkbook.Path & "\extract_report.txt"
        End If
    End If
    If filePath = "" Or Not Fso.FileExists(filePath) Then
        filePath = GetSetting(APP_NAME, "Last", "Report", "")
    End If
    If filePath = "" Or Not Fso.FileExists(filePath) Then
        MsgBox "No report found yet. Run Extract Data first.", vbInformation, "Lab Tools"
        Exit Sub
    End If
    CreateObject("WScript.Shell").Run "notepad.exe " & Q(filePath), 1, False
End Sub

Public Sub ChangeOrcaFolder()
    Dim wb As Workbook
    If Not ReadyToRun(wb) Then Exit Sub
    Dim choice As Long
    choice = Ask("Lab Tools - ORCA Folder", _
                 "Where should this workbook's ORCA inputs go?" & vbCrLf & vbCrLf & _
                 "Now: " & OrcaDestination(GetOrcaFolder(wb)) & vbCrLf & vbCrLf & _
                 "Next to the logs (default): each log folder gets an Orca folder with the " & _
                 "inputs and an empty Output folder for ORCA's results." & vbCrLf & vbCrLf & _
                 "Choose a folder: the same subfolders as the log folder are made there, each with its Orca and " & _
                 "Output folders. Extract Data also reads ORCA's results from it.", _
                 "Next to the logs", "Choose a folder...")
    If choice = 1 Then
        On Error Resume Next
        DeleteSetting APP_NAME, "OrcaFolders", wb.FullName
        On Error GoTo 0
    ElseIf choice = 2 Then
        If PickOrcaFolder(wb) = "" Then Exit Sub
    Else
        Exit Sub
    End If
    MsgBox "ORCA inputs for this workbook go to:" & vbCrLf & OrcaDestination(GetOrcaFolder(wb)), vbInformation, "Lab Tools"
End Sub

Public Sub OpenOrcaReport()
    Dim filePath As String
    If Not ActiveWorkbook Is Nothing Then
        If ActiveWorkbook.Path <> "" And TypeName(ActiveSheet) = "Worksheet" Then
            filePath = OrcaReportPath(ActiveWorkbook.Path, ActiveSheet.Name)
        End If
    End If
    If filePath = "" Or Not Fso.FileExists(filePath) Then filePath = GetSetting(APP_NAME, "Last", "OrcaReport", "")
    If filePath = "" Or Not Fso.FileExists(filePath) Then
        MsgBox "No ORCA inputs report found yet. Run Make ORCA Inputs first.", vbInformation, "Lab Tools"
        Exit Sub
    End If
    CreateObject("WScript.Shell").Run "notepad.exe " & Q(filePath), 1, False
End Sub

' Make SI Tables: writes the Supporting Information of the active sheet in the lab's format: the si rows in the
' sheet's order, numbered 1..N, each with its title, optimized geometry and thermochemistry from its log
' (make_si_tables.py, si_tables.py: the reference rules). Either a new Word file next to the workbook, <sheet>_SI.docx (_SI_2, ... if it exists; never
' replaced), or added at the end of a .docx the user picks (it must be closed in Word: Retry until it is; the file is
' replaced only once the new version is complete). Python's progress shows in the status bar. The workbook is not
' changed.
Public Sub MakeSiTables()
    Dim wb As Workbook
    If Not ReadyToRun(wb) Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Select the worksheet whose structures go into the SI, then click Make SI Tables again.", _
               vbExclamation, "Lab Tools"
        Exit Sub
    End If
    Dim logFolder As String
    logFolder = GetLogFolder(wb)
    If logFolder = "" Then
        logFolder = PickLogFolder(wb)
        If logFolder = "" Then Exit Sub
    End If
    Dim sheetName As String
    sheetName = ActiveSheet.Name

    Dim choice As Long
    choice = Ask("Lab Tools - Make SI Tables", _
           "Sheet: " & sheetName & vbCrLf & _
           "Gaussian logs read from: " & logFolder & vbCrLf & vbCrLf & _
           "Every row marked ""si"" in column C goes into the SI in the sheet's order (top to bottom; the numbers " & _
           "in column C don't change the order), numbered 1, 2, 3 ... Each gets its description from column B as " & _
           "the title, its coordinates (the first Standard orientation after " & _
           """Optimized"" in its log) and the thermochemistry block near the end of its log." & _
           vbCrLf & vbCrLf & _
           "New Word file: " & wb.Path & "\" & sheetName & "_SI.docx (an existing one is never replaced: _SI_2, ...)." & _
           vbCrLf & _
           "Add to a Word file: you pick a .docx and the structures are added at its end (close it in Word first)." & _
           vbCrLf & vbCrLf & _
           "A log that didn't finish normally but still has its coordinates and energies is kept and HIGHLIGHTED " & _
           "in Word, so the team can check it (the report gives its page). Rows with a red name or no numbers in " & _
           "their log are left out and listed in the report. The workbook is not changed.", _
           "New Word file", "Add to a Word file", True)
    If choice = 0 Then Exit Sub
    Dim intoDoc As String
    If choice = 2 Then
        Dim lastDoc As String
        lastDoc = GetSetting(APP_NAME, "Si", "LastDocx", "")
        On Error Resume Next
        If lastDoc <> "" Then ChDrive Left(lastDoc, 1): ChDir Fso.GetParentFolderName(lastDoc)
        On Error GoTo 0
        Dim picked As Variant
        picked = Application.GetOpenFilename("Word documents (*.docx),*.docx", , _
                                             "Choose the Word file to add the SI tables to")
        If VarType(picked) = vbBoolean Then Exit Sub
        intoDoc = CStr(picked)
        SaveSetting APP_NAME, "Si", "LastDocx", intoDoc
    End If

    Dim pythonPath As String, scriptFolder As String
    If Not LoadConfig(pythonPath, scriptFolder, True) Then Exit Sub
    Dim script As String
    script = scriptFolder & "\make_si_tables.py"
    If Not Fso.FileExists(script) Then
        Notify "Cannot find " & script & vbCrLf & "Check script_folder in " & ConfigPath(), vbCritical, True
        Exit Sub
    End If

    Dim report As String
    report = Replace(SheetReportPath(wb.Path, sheetName), "_report.txt", "_si_report.txt")
    On Error Resume Next
    If Fso.FileExists(report) Then Fso.DeleteFile report, True
    On Error GoTo 0
    Dim cmd As String, exitCode As Long, summary As String
    cmd = Q(WindowlessPython(pythonPath)) & " " & Q(script) & " --workbook " & Q(wb.FullName) & _
          " --sheet " & Q(sheetName) & " --logs " & Q(logFolder) & _
          IIf(intoDoc = "", "", " --into " & Q(intoDoc)) & " --report " & Q(report)
    Do
        exitCode = RunPython(cmd, report, summary, "Lab Tools: writing the SI tables from the Gaussian logs...")
        If exitCode <> 6 Then Exit Do
        ' 6: the Word file to add to is open in Word (or gone); nothing was changed
        If Ask("Lab Tools - Make SI Tables", summary, "Retry", , True) = 0 Then Exit Sub
    Loop
    If exitCode <> 0 Then
        Notify "Make SI Tables did not finish (exit code " & exitCode & ")." & vbCrLf & vbCrLf & summary, _
               vbExclamation, True
        Exit Sub
    End If
    Dim docPath As String, pos As Long
    pos = InStr(summary, "Word file: ")
    If pos > 0 Then docPath = Trim(Split(Mid(summary, pos + Len("Word file: ")), vbCr)(0))
    If docPath <> "" And Fso.FileExists(docPath) Then
        If Ask("Lab Tools", summary & vbCrLf & "Report: " & report, "Open the Word file", "Close") = 1 Then
            CreateObject("WScript.Shell").Run Q(docPath), 1, False
        End If
    Else
        Notify summary & vbCrLf & "Report: " & report, vbInformation, True
    End If
End Sub

' Make AP Inputs: AP happens in a copy of the workbook, <workbook>_AP.xlsx next to it (the original is never changed):
' the copy is made and opened, the two yellow rows (<name>_1_3 and AP) are added under every structure of the active
' sheet that needs AP (make_ap_inputs.ap_structures) and doesn't have them, the copy is saved, and <name>_1_3.gjf, the
' triplet single point, is written for each of those structures. Run on an _AP workbook, it works in that workbook.
' The inputs go into a folder the user chooses or a new AP_<sheet> folder; it is remembered, and Extract AP reads the
' _1_3.log results from it. %nprocshared and %mem are asked each time (the last values are suggested).
Public Sub MakeApInputs()
    Const TITLE As String = "Lab Tools - Make AP Inputs"
    Dim wb As Workbook
    If Not ReadyToRun(wb) Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Select the worksheet with the structures, then click Make AP Inputs again.", vbExclamation, "Lab Tools"
        Exit Sub
    End If
    Dim logFolder As String
    logFolder = GetLogFolder(wb)
    If logFolder = "" Then
        logFolder = PickLogFolder(wb)
        If logFolder = "" Then Exit Sub
    End If
    Dim sheetName As String
    sheetName = ActiveSheet.Name

    ' The workbook the AP rows go into: this one if it already is an _AP copy, else a new (or replaced) copy.
    Dim inPlace As Boolean, target As String, existing As String
    inPlace = IsApBook(wb)
    If Not inPlace Then
        existing = ApCopyPath(wb, 1)
        target = existing
        If Fso.FileExists(existing) Then
            target = ApCopyPath(wb, 2)
            Select Case Ask(TITLE, Fso.GetFileName(existing) & " already exists next to this workbook." & vbCrLf & _
                            vbCrLf & "Create a new file (recommended): " & Fso.GetFileName(target) & vbCrLf & vbCrLf & _
                            "Replace " & Fso.GetFileName(existing) & ": it becomes a new copy of this workbook (what was " & _
                            "filled in it is lost).", "Create a new file", "Replace " & Fso.GetFileName(existing), True)
                Case 0: Exit Sub
                Case 2: target = existing
            End Select
        End If
    End If

    Dim newFolder As String, choice As Long, apFolder As String
    newFolder = NewApFolder(wb, sheetName)
    choice = Ask(TITLE, _
                 "Sheet: " & sheetName & vbCrLf & _
                 "Gaussian logs read from: " & logFolder & vbCrLf & _
                 IIf(inPlace, "AP rows: added in this workbook (an _AP copy), which is then saved.", _
                     "AP rows: added in a copy, " & Fso.GetFileName(target) & ", next to this workbook. " & _
                     "This workbook is not changed.") & vbCrLf & vbCrLf & _
                 "For every structure that needs AP (marked si, a singlet, S**2 before above 0, or already with a " & _
                 "yellow <name>_1_3 row), two yellow rows (<name>_1_3 and AP) are added under it if it doesn't have " & _
                 "them, and a triplet single-point input <name>_1_3.gjf is made from the optimized geometry in " & _
                 "<name>.log: the same charge, multiplicity 3. Inputs that already exist in the folder are never " & _
                 "replaced." & vbCrLf & vbCrLf & _
                 "Run the inputs on the cluster and put the _1_3.log results in the same folder, then click " & _
                 "Extract AP in the _AP workbook." & vbCrLf & vbCrLf & _
                 "New folder: " & newFolder & vbCrLf & _
                 "Choose a folder: put them in a folder you pick (for example an earlier AP folder)." & _
                 IIf(GetApFolder(wb) = "", "", vbCrLf & "(Last time: " & GetApFolder(wb) & ")"), _
                 "New folder", "Choose a folder...", True)
    If choice = 0 Then Exit Sub
    If choice = 1 Then
        apFolder = newFolder
    Else
        With Application.FileDialog(MSO_FOLDER_PICKER)
            .Title = "Choose the folder for the AP inputs (_1_3.gjf)"
            .AllowMultiSelect = False
            If GetApFolder(wb) <> "" Then .InitialFileName = GetApFolder(wb) & "\"
            If .Show <> -1 Then Exit Sub
            apFolder = .SelectedItems(1)
        End With
    End If

    Dim nprocs As String, memory As String
    nprocs = AskWholeNumber("Number of processors for each Gaussian job (the %nprocshared line):", _
                            "Lab Tools - AP processors", GetSetting(APP_NAME, "Ap", "NProcs", "60"))
    If nprocs = "" Then Exit Sub
    memory = Trim(InputBox("Memory for each Gaussian job (the %mem line), for example 60GB:", "Lab Tools - AP memory", _
                           GetSetting(APP_NAME, "Ap", "Memory", "60GB")))
    If memory = "" Then Exit Sub

    Dim pythonPath As String, scriptFolder As String
    If Not LoadConfig(pythonPath, scriptFolder, True) Then Exit Sub
    Dim script As String
    script = scriptFolder & "\make_ap_inputs.py"
    If Not Fso.FileExists(script) Then
        Notify "Cannot find " & script & vbCrLf & "Check script_folder in " & ConfigPath(), vbCritical, True
        Exit Sub
    End If

    Dim book As Workbook, isNew As Boolean
    If inPlace Then
        If wb.ReadOnly Then
            Notify "This workbook is open read-only, so rows can't be added to it. Open it with editing allowed.", _
                   vbExclamation, True
            Exit Sub
        End If
        Set book = wb
    Else
        Set book = MakeCopy(wb, target, isNew)
        If book Is Nothing Then Exit Sub
        SetLogFolder book, logFolder
    End If

    Dim report As String
    report = ApReportPath(book.Path, sheetName)
    On Error Resume Next
    If Fso.FileExists(report) Then Fso.DeleteFile report, True
    On Error GoTo 0
    Dim cmd As String, exitCode As Long, summary As String
    cmd = Q(WindowlessPython(pythonPath)) & " " & Q(script) & " --workbook " & Q(book.FullName) & _
          " --sheet " & Q(sheetName) & " --logs " & Q(logFolder) & " --ap-folder " & Q(apFolder) & _
          " --nprocs " & nprocs & " --mem " & Q(memory) & " --add-rows true --report " & Q(report)
    exitCode = RunPython(cmd, report, summary, "Lab Tools: adding the AP rows and making the AP inputs...")
    If exitCode = 0 Then
        book.Save
        book.Activate
        book.Worksheets(sheetName).Activate
        SaveSetting APP_NAME, "ApFolders", book.FullName, apFolder
        SaveSetting APP_NAME, "ApFolders", wb.FullName, apFolder
        SaveSetting APP_NAME, "Last", "ApReport", report
        SaveSetting APP_NAME, "Ap", "NProcs", nprocs
        SaveSetting APP_NAME, "Ap", "Memory", memory
        Notify summary & vbCrLf & "AP workbook: " & book.FullName & vbCrLf & "Report: " & report & _
               IIf(inPlace, "", vbCrLf & vbCrLf & "The original workbook was not changed. Run Extract AP in " & _
                   book.Name & " once the _1_3.log results are back."), vbInformation, True
    Else
        If inPlace Then
            Notify "Make AP Inputs did not finish (exit code " & exitCode & "), so the workbook was NOT saved; rows " & _
                   "may already have been added: close it without saving to undo them." & vbCrLf & vbCrLf & summary, _
                   vbExclamation, True
        Else
            DropCopy book, target, isNew
            Notify "Make AP Inputs did not finish (exit code " & exitCode & ")." & vbCrLf & vbCrLf & summary, _
                   vbExclamation, True
        End If
    End If
End Sub


' Opens the Extract AP report of the active sheet (next to an _AP workbook), else its Make AP Inputs report, else the
' last AP report made on this computer.
Public Sub OpenApReport()
    Dim filePath As String
    If Not ActiveWorkbook Is Nothing Then
        If ActiveWorkbook.Path <> "" And TypeName(ActiveSheet) = "Worksheet" Then
            filePath = Replace(SheetReportPath(ActiveWorkbook.Path, ActiveSheet.Name), "_report.txt", "_ap_report.txt")
            If Not Fso.FileExists(filePath) Then filePath = ApReportPath(ActiveWorkbook.Path, ActiveSheet.Name)
        End If
    End If
    If filePath = "" Or Not Fso.FileExists(filePath) Then filePath = GetSetting(APP_NAME, "Last", "ApReport", "")
    If filePath = "" Or Not Fso.FileExists(filePath) Then
        MsgBox "No AP report found yet. Run Make AP Inputs or Extract AP first.", vbInformation, "Lab Tools"
        Exit Sub
    End If
    CreateObject("WScript.Shell").Run "notepad.exe " & Q(filePath), 1, False
End Sub

' Extract AP: fills the yellow <name>_1_3 and AP rows of the active sheet (Make AP Inputs adds them, in the _AP copy)
' from the _1_3.log results in the AP folder: only empty cells, or every AP cell ("Rewrite the AP rows", each change
' listed in the report). It works in the open workbook and saves it; on a workbook that isn't an _AP copy it asks
' first. It never adds rows.
Public Sub ExtractAp()
    Const TITLE As String = "Lab Tools - Extract AP"
    Dim wb As Workbook
    If Not ReadyToRun(wb) Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Select the worksheet with the AP rows, then click Extract AP again.", vbExclamation, "Lab Tools"
        Exit Sub
    End If
    If wb.ReadOnly Then
        MsgBox "This workbook is open read-only, so it can't be filled. Open it with editing allowed.", _
               vbExclamation, "Lab Tools"
        Exit Sub
    End If
    Dim sheetName As String, logFolder As String, apFolder As String
    sheetName = ActiveSheet.Name
    If Not IsApBook(wb) Then
        If Ask(TITLE, wb.Name & " is not an _AP workbook (Make AP Inputs makes one: <workbook>_AP.xlsx, with the " & _
               "yellow AP rows added)." & vbCrLf & vbCrLf & "Extract AP fills the AP rows of the workbook that is open " & _
               "and saves it. Fill this workbook anyway?", "Fill this workbook", , True) = 0 Then Exit Sub
    End If
    logFolder = GetLogFolder(wb)
    If logFolder = "" Then
        logFolder = PickLogFolder(wb)
        If logFolder = "" Then Exit Sub
    End If

    ' Where the _1_3.log results are: the AP folder Make AP Inputs used, or one the user picks.
    apFolder = GetApFolder(wb)
    Dim choice As Long
    If apFolder <> "" Then
        choice = Ask(TITLE, "The _1_3.log results (from the cluster) are read from the AP folder:" & vbCrLf & apFolder & _
                     vbCrLf & vbCrLf & "Use it, or choose another folder?", "Use this folder", "Choose a folder...", True)
        If choice = 0 Then Exit Sub
        If choice = 2 Then apFolder = ""
    End If
    If apFolder = "" Then
        With Application.FileDialog(MSO_FOLDER_PICKER)
            .Title = "Choose the folder with the _1_3.log results (the AP folder)"
            .AllowMultiSelect = False
            If .Show <> -1 Then Exit Sub
            apFolder = .SelectedItems(1)
        End With
    End If
    ' Make AP Inputs only writes the inputs: the _1_3.log results exist once the jobs have run on the cluster.
    If Dir(apFolder & "\*_1_3.log") = "" Then
        If Ask(TITLE, "There are no _1_3.log results in" & vbCrLf & apFolder & vbCrLf & "yet." & vbCrLf & vbCrLf & _
               "That folder gets the _1_3.gjf inputs from Make AP Inputs; the .log results appear there once you have " & _
               "run those inputs on the cluster and copied the .log files back into it (keep their names)." & vbCrLf & _
               vbCrLf & "Continue anyway: only AP rows whose triplet values are already typed in get their formulas.", _
               "Continue anyway", , True) = 0 Then Exit Sub
    End If

    Dim mode As Long
    mode = Ask(TITLE, _
               "Sheet: " & sheetName & vbCrLf & "Structure logs from: " & logFolder & vbCrLf & _
               "AP results (_1_3.log) from: " & apFolder & vbCrLf & vbCrLf & _
               "The yellow _1_3 and AP rows of this workbook are filled from the _1_3.log results and the workbook is " & _
               "saved." & vbCrLf & vbCrLf & _
               "Only fill empty cells (recommended): values and formulas already in the AP rows are kept." & vbCrLf & _
               vbCrLf & "Rewrite the AP rows: every _1_3 and AP cell the tool fills is written again (for example to " & _
               "correct old AP formulas); the report lists every cell that changed, with its old value.", _
               "Only fill empty cells", "Rewrite the AP rows", True)
    If mode = 0 Then Exit Sub

    Dim reactants As String
    If Not AskReactants(sheetName, reactants) Then Exit Sub
    Dim pythonPath As String, scriptFolder As String, script As String
    If Not LoadConfig(pythonPath, scriptFolder, True) Then Exit Sub
    script = scriptFolder & "\extract_ap.py"
    If Not Fso.FileExists(script) Then
        Notify "Cannot find " & script & vbCrLf & "Check script_folder in " & ConfigPath(), vbCritical, True
        Exit Sub
    End If
    SaveSetting APP_NAME, "ApFolders", wb.FullName, apFolder

    Dim report As String, cmd As String, exitCode As Long, summary As String
    report = Replace(SheetReportPath(wb.Path, sheetName), "_report.txt", "_ap_report.txt")
    On Error Resume Next
    If Fso.FileExists(report) Then Fso.DeleteFile report, True
    On Error GoTo 0
    cmd = Q(WindowlessPython(pythonPath)) & " " & Q(script) & " --workbook " & Q(wb.FullName) & _
          " --sheet " & Q(sheetName) & " --logs " & Q(logFolder) & " --ap-folder " & Q(apFolder) & _
          " --overwrite " & IIf(mode = 2, "true", "false") & _
          IIf(reactants = "", "", " --reactants " & Q(reactants)) & " --report " & Q(report)
    exitCode = RunPython(cmd, report, summary, "Lab Tools: extracting AP from the _1_3.log files...")
    If exitCode = 0 Then
        wb.Save
        SaveSetting APP_NAME, "Last", "ApReport", report
        Notify summary & vbCrLf & "The workbook was filled and saved: " & wb.FullName & vbCrLf & "Report: " & report, _
               vbInformation, True
    Else
        Notify "Extract AP did not finish (exit code " & exitCode & "), so the workbook was NOT saved. Some cells may " & _
               "already be filled: close it without saving to undo them." & vbCrLf & vbCrLf & summary, vbExclamation, True
    End If
End Sub

' An _AP copy made by Make AP Inputs: <name>_AP or <name>_AP_<n>.
Private Function IsApBook(wb As Workbook) As Boolean
    With CreateObject("VBScript.RegExp")
        .Pattern = "_AP(_\d+)?$"
        .IgnoreCase = True
        IsApBook = .Test(Fso.GetBaseName(wb.Name))
    End With
End Function

' <workbook folder>\<name>_AP.<ext> (from = 1), or the first of _AP_2, _AP_3 ... (from = 2) that doesn't exist yet.
Private Function ApCopyPath(wb As Workbook, from As Long) As String
    Dim stem As String, n As Long
    stem = wb.Path & "\" & Fso.GetBaseName(wb.Name) & "_AP"
    ApCopyPath = stem & "." & Fso.GetExtensionName(wb.Name)
    If from = 1 Then Exit Function
    n = 2
    Do While Fso.FileExists(stem & "_" & n & "." & Fso.GetExtensionName(wb.Name))
        n = n + 1
    Loop
    ApCopyPath = stem & "_" & n & "." & Fso.GetExtensionName(wb.Name)
End Function

' Saves a copy of wb as target and opens it (Nothing, with a message, if that fails or target is open in Excel).
' isNew: whether target didn't exist before (so a failed run can delete it again).
Private Function MakeCopy(wb As Workbook, target As String, ByRef isNew As Boolean) As Workbook
    Dim other As Workbook
    For Each other In Application.Workbooks
        If LCase(other.FullName) = LCase(target) Then
            Notify Fso.GetFileName(target) & " is open in Excel. Close it, then try again.", vbExclamation, True
            Exit Function
        End If
    Next
    isNew = Not Fso.FileExists(target)
    Dim book As Workbook
    On Error Resume Next
    wb.SaveCopyAs target
    If Err.Number = 0 Then Set book = Application.Workbooks.Open(target)
    If Err.Number <> 0 Or book Is Nothing Then
        Dim reason As String
        reason = Err.Description
        Err.Clear
        On Error GoTo 0
        Notify "Could not create " & target & vbCrLf & reason, vbCritical, True
        Exit Function
    End If
    On Error GoTo 0
    Set MakeCopy = book
End Function

' After a failed run: closes the copy without saving and, if it was new, deletes it and its remembered folders.
Private Sub DropCopy(book As Workbook, target As String, isNew As Boolean)
    book.Close False
    If isNew Then
        On Error Resume Next
        Fso.DeleteFile target, True
        DeleteSetting APP_NAME, "LogFolders", target
        DeleteSetting APP_NAME, "ApFolders", target
        On Error GoTo 0
    End If
End Sub


Private Function ApReportPath(folder As String, sheetName As String) As String
    ApReportPath = Replace(SheetReportPath(folder, sheetName), "_report.txt", "_ap_inputs_report.txt")
End Function

' <workbook folder>\AP_<sheet name> (e.g. AP_MOL-H_SET_A), so the sheets' inputs don't get mixed up, with _2, _3 ...
' if that folder already exists. Characters a folder name can't have become "_".
Private Function NewApFolder(wb As Workbook, sheetName As String) As String
    Dim stem As String, part As String, bad As Variant, n As Long
    part = sheetName
    For Each bad In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        part = Replace(part, bad, "_")
    Next
    stem = wb.Path & "\AP_" & Trim(part)
    NewApFolder = stem
    n = 1
    Do While Fso.FolderExists(NewApFolder)
        n = n + 1
        NewApFolder = stem & "_" & n
    Loop
End Function

' GaussView mode (the GaussView button): while on, a double-click on a name in column A of any sheet opens
' <name>.log from that workbook's log folder in GaussView, instead of editing the cell. Off again when Excel restarts.
' While on, the cursor over the cells is a plain arrow instead of Excel's white cross (Excel's built-in cursors are the
' only ones it keeps), and the status bar says what a double-click does.
Public Sub SetGaussViewMode(turnOn As Boolean)
    If turnOn Then
        HookDoubleClick
        Application.Cursor = xlNorthwestArrow
        ScheduleWatchdog
    Else
        Set gvEvents = Nothing
        Application.Cursor = xlDefault
    End If
    ClearStatusBar
End Sub

Private Sub HookDoubleClick()
    If gvEvents Is Nothing Then
        Set gvEvents = New LabToolsEvents
        Set gvEvents.App = Application
    End If
End Sub

' A VBA reset (the End button on an error box, an edit to the code) drops everything VBA holds, the double-click hook
' too, while the button stays pressed and the cursor stays an arrow. Excel keeps the cursor and its OnTime list, so
' while the cursor says the mode is on, this runs every few seconds and hooks the double-click again. It must not
' change any cell: a macro that does clears Excel's Undo list (tested; this one leaves Undo alone).
Public Sub GaussViewWatchdog()
    watchdogAt = 0
    If Application.Cursor <> xlNorthwestArrow Then Exit Sub      ' the mode was turned off: stop
    If gvEvents Is Nothing Then
        HookDoubleClick
        ClearStatusBar
    End If
    ScheduleWatchdog
End Sub

Private Sub ScheduleWatchdog()
    If watchdogAt > Now Then Exit Sub                             ' one already waiting
    watchdogAt = Now + TimeSerial(0, 0, WATCHDOG_SECONDS)
    On Error Resume Next
    Application.OnTime watchdogAt, "'" & ThisWorkbook.Name & "'!GaussViewWatchdog"
End Sub

' Hands the status bar back to Excel, or to the GaussView mode's message while that is on.
Private Sub ClearStatusBar()
    If gvEvents Is Nothing Then
        Application.StatusBar = False
    Else
        Application.StatusBar = "GaussView mode on: double-click a name in column A to open its log. " & _
                                "Click Open in GaussView again to turn it off."
    End If
End Sub

' Called by LabToolsEvents for a double-click on a non-empty cell in column A. Finds the log the same way Extract Data
' does (the name plus .log, any case, in the log folder or its subfolders). Returns False when the double-click should
' edit the cell as usual: a workbook never saved, or one without a log folder whose user says it has no logs.
Public Function OpenInGaussView(cell As Range) As Boolean
    Const TITLE As String = "Lab Tools - GaussView"
    On Error GoTo Failed
    Dim wb As Workbook
    Set wb = cell.Worksheet.Parent
    If wb.Path = "" Then Exit Function
    OpenInGaussView = True
    Dim logFolder As String
    logFolder = GetLogFolder(wb)
    If logFolder = "" Then
        If MsgBox("Open in GaussView is on, but this workbook has no log folder yet." & vbCrLf & vbCrLf & _
                  "Yes: choose the folder with this workbook's Gaussian .log files, then open " & _
                  Trim(CStr(cell.Value)) & "." & vbCrLf & _
                  "No: edit the cell as usual.", vbQuestion + vbYesNo, TITLE) = vbNo Then
            OpenInGaussView = False
            Exit Function
        End If
        logFolder = PickLogFolder(wb)
        If logFolder = "" Then Exit Function
    End If
    Dim gview As String
    gview = GaussViewPath()
    If gview = "" Then Exit Function

    Dim key As String, found As String
    key = LCase(Trim(CStr(cell.Value)))
    If Right(key, 4) <> ".log" Then key = key & ".log"
    found = FindLog(logFolder, key, False)
    ' Not there (or moved) since the folder was last searched: search again, the log may be new.
    If found = "" Then
        found = FindLog(logFolder, key, True)
    ElseIf InStr(found, vbLf) = 0 Then
        If Not Fso.FileExists(found) Then found = FindLog(logFolder, key, True)
    End If

    If found = "" Then
        MsgBox "No file named " & key & " in" & vbCrLf & logFolder & vbCrLf & "or its subfolders." & vbCrLf & vbCrLf & _
               "(Log Folder on the Lab Tools tab picks a different folder.)", vbExclamation, TITLE
    ElseIf InStr(found, vbLf) > 0 Then
        MsgBox key & " is in more than one folder, so it is not clear which one to open:" & vbCrLf & vbCrLf & found, _
               vbExclamation, TITLE
    Else
        LaunchGaussView gview, found
    End If
    Exit Function
Failed:
    ClearStatusBar
    MsgBox "Could not open the log in GaussView:" & vbCrLf & Err.Description, vbExclamation, TITLE
End Function

' GaussView runs once per computer, and a log handed to the running copy on its command line gets the first file's
' Results > Summary. open_in_gaussview.py does File > Open in the running copy instead (or starts GaussView with the log
' when none is running). Without Python or the script, GaussView is started directly.
Private Sub LaunchGaussView(gview As String, logPath As String)
    Dim pythonPath As String, scriptFolder As String, script As String
    If LoadConfig(pythonPath, scriptFolder, False) Then
        script = scriptFolder & "\open_in_gaussview.py"
        If Fso.FileExists(script) Then
            CreateObject("WScript.Shell").Run Q(WindowlessPython(pythonPath)) & " " & Q(script) & _
                " --gview " & Q(gview) & " --log " & Q(logPath), 0, False
            Exit Sub
        End If
    End If
    Shell Q(gview) & " " & Q(logPath), vbNormalFocus
End Sub

' The path of the log file key (lowercase, with .log), "" if none, or several paths joined by vbLf. The folder's
' .log files are listed once and kept until another folder is searched or rescan is True.
Private Function FindLog(folder As String, key As String, rescan As Boolean) As String
    If rescan Or logIndex Is Nothing Or LCase(folder) <> LCase(logIndexFolder) Then
        Application.StatusBar = "Lab Tools: listing the .log files in " & folder & "..."
        Set logIndex = ListLogs(folder)
        logIndexFolder = folder
        ClearStatusBar
    End If
    If logIndex.Exists(key) Then FindLog = logIndex(key)
End Function

' Every .log file in folder and its subfolders: lowercase file name -> path(s).
Private Function ListLogs(folder As String) As Object
    Dim index As Object, pending As New Collection, current As String, entry As String, key As String, subFolder As Object
    Set index = CreateObject("Scripting.Dictionary")
    pending.Add folder
    Do While pending.Count > 0
        current = pending(1)
        pending.Remove 1
        For Each subFolder In Fso.GetFolder(current).SubFolders
            pending.Add subFolder.Path
        Next
        If Right(current, 1) <> "\" Then current = current & "\"
        ' Dir is much faster than FileSystemObject on the network drive. "*.log" also matches longer extensions.
        entry = Dir(current & "*.log", vbNormal Or vbReadOnly Or vbHidden Or vbSystem Or vbArchive)
        Do While entry <> ""
            key = LCase(entry)
            If Right(key, 4) = ".log" Then
                If index.Exists(key) Then
                    index(key) = index(key) & vbLf & current & entry
                Else
                    index.Add key, current & entry
                End If
            End If
            entry = Dir()
        Loop
    Loop
    Set ListLogs = index
End Function

' gview.exe: the one chosen before on this computer, else the usual install folders, else asked once and remembered.
Private Function GaussViewPath() As String
    Dim candidate As Variant
    GaussViewPath = GetSetting(APP_NAME, "GaussView", "Path", "")
    If GaussViewPath <> "" Then
        If Fso.FileExists(GaussViewPath) Then Exit Function
    End If
    For Each candidate In Array("C:\G16W\gview.exe", "C:\G09W\gview.exe", "C:\GaussView6\gview.exe", _
                                Environ("ProgramFiles") & "\G16W\gview.exe", Environ("ProgramFiles") & "\GaussView6\gview.exe", _
                                Environ("ProgramFiles(x86)") & "\G09W\gview.exe")
        If Fso.FileExists(candidate) Then
            GaussViewPath = candidate
            Exit Function
        End If
    Next
    GaussViewPath = ""
    MsgBox "GaussView was not found in the usual folders. Choose gview.exe in the next window " & _
           "(it is remembered on this computer).", vbInformation, "Lab Tools - GaussView"
    With Application.FileDialog(MSO_FILE_PICKER)
        .Title = "Choose GaussView (gview.exe)"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Programs", "*.exe"
        If .Show <> -1 Then Exit Function
        GaussViewPath = .SelectedItems(1)
    End With
    SaveSetting APP_NAME, "GaussView", "Path", GaussViewPath
End Function

' Runs the Python script and returns its exit code (-1 if it could not start).
' sheetName = "" fills every sheet; a name fills only that sheet.
' showMessages:=False makes it silent (used for automated testing).
' inPlace:=True fills wb itself and saves it; otherwise a copy in a new folder is filled.
' reactants: the reactant rows for the DH columns ("6,10"; "0" = none); "" = not asked, the DH columns are left alone.
Public Function RunExtraction(wb As Workbook, sheetName As String, logFolder As String, _
                              overwrite As Boolean, showMessages As Boolean, _
                              Optional inPlace As Boolean = False, Optional reactants As String = "") As Long
    RunExtraction = -1
    Dim pythonPath As String, scriptFolder As String
    If Not LoadConfig(pythonPath, scriptFolder, showMessages) Then Exit Function

    Dim script As String
    script = scriptFolder & "\run_from_excel.py"
    If Not Fso.FileExists(script) Then
        Notify "Cannot find " & script & vbCrLf & "Check script_folder in " & ConfigPath(), vbCritical, showMessages
        Exit Function
    End If
    If Not Fso.FolderExists(logFolder) Then
        Notify "Log folder not found: " & logFolder & vbCrLf & "Use 'Log Folder' on the Lab Tools tab to pick it again.", vbCritical, showMessages
        Exit Function
    End If

    If inPlace Then
        RunExtraction = RunInPlace(wb, sheetName, logFolder, overwrite, showMessages, pythonPath, script, reactants)
        Exit Function
    End If

    ' Copy mode: the original workbook is not changed; a copy goes into a new folder and the copy gets filled.
    Dim outFolder As String, copyPath As String, report As String
    outFolder = NewOutputFolder(wb)
    ' Excel cannot have two workbooks with the same file name open, so the copy is named after its folder.
    copyPath = outFolder & "\" & Fso.GetFileName(outFolder) & "." & Fso.GetExtensionName(wb.Name)
    report = SheetReportPath(outFolder, sheetName)

    Dim copyBook As Workbook
    On Error Resume Next
    Fso.CreateFolder outFolder
    wb.SaveCopyAs copyPath
    If Err.Number = 0 Then Set copyBook = Application.Workbooks.Open(copyPath)
    If Err.Number <> 0 Or copyBook Is Nothing Then
        Dim reason As String
        reason = Err.Description
        Err.Clear
        Fso.DeleteFolder outFolder, True
        On Error GoTo 0
        Notify "Could not create the extracted copy in " & outFolder & vbCrLf & reason, vbCritical, showMessages
        Exit Function
    End If
    On Error GoTo 0
    wb.Activate
    ' The copy opens as the active workbook: give it the original's folders, so the next button click on it doesn't
    ' ask for a log folder again.
    SetLogFolder copyBook, logFolder
    If GetOrcaFolder(wb) <> "" Then SaveSetting APP_NAME, "OrcaFolders", copyBook.FullName, GetOrcaFolder(wb)

    Dim cmd As String, exitCode As Long, summary As String
    cmd = PythonCommand(pythonPath, script, copyBook, sheetName, logFolder, overwrite, report, False, GetOrcaFolder(wb), _
                        reactants)
    exitCode = RunPython(cmd, report, summary)
    RunExtraction = exitCode

    If exitCode = 0 Then
        copyBook.Save
        copyBook.Activate
        SaveSetting APP_NAME, "Last", "Report", report
        Notify summary & vbCrLf & "Filled copy and report saved in:" & vbCrLf & outFolder & vbCrLf & vbCrLf & _
               "The original workbook was not changed.", vbInformation, showMessages
    Else
        copyBook.Close False
        On Error Resume Next
        Fso.DeleteFile copyPath, True
        Fso.DeleteFolder outFolder, True
        DeleteSetting APP_NAME, "LogFolders", copyPath
        DeleteSetting APP_NAME, "OrcaFolders", copyPath
        On Error GoTo 0
        Notify "Extract Data did not finish (exit code " & exitCode & "), so nothing was saved." & vbCrLf & vbCrLf & summary, _
               vbExclamation, showMessages
    End If
End Function

' In-place mode: fills wb itself, saves it on success, and replaces that sheet's report next to it.
Private Function RunInPlace(wb As Workbook, sheetName As String, logFolder As String, overwrite As Boolean, _
                            showMessages As Boolean, pythonPath As String, script As String, reactants As String) As Long
    RunInPlace = -1
    If wb.ReadOnly Then
        Notify "This workbook is open read-only, so it cannot be filled in place." & vbCrLf & _
               "Choose No (new folder) instead, or open it with editing allowed.", vbExclamation, showMessages
        Exit Function
    End If

    Dim report As String
    report = SheetReportPath(wb.Path, sheetName)
    ' Remove last run's report first, so a run that fails to start can't show the old summary.
    On Error Resume Next
    If Fso.FileExists(report) Then Fso.DeleteFile report, True
    On Error GoTo 0
    Dim cmd As String, exitCode As Long, summary As String
    cmd = PythonCommand(pythonPath, script, wb, sheetName, logFolder, overwrite, report, True, GetOrcaFolder(wb), reactants)
    exitCode = RunPython(cmd, report, summary)
    RunInPlace = exitCode

    If exitCode = 0 Then
        wb.Save
        SaveSetting APP_NAME, "Last", "Report", report
        Notify summary & vbCrLf & "The workbook was filled and saved." & vbCrLf & "Report: " & report, _
               vbInformation, showMessages
    Else
        Notify "Extract Data did not finish (exit code " & exitCode & "), so the workbook was NOT saved." & vbCrLf & _
               "Some cells may already be filled: close the workbook without saving to undo them." & vbCrLf & vbCrLf & _
               summary, vbExclamation, showMessages
    End If
End Function

' <folder>\<sheet>_report.txt: named after the sheet only, one per sheet, so filling another sheet later keeps this
' sheet's report. sheetName = "" (every sheet, only used by tests) gives extract_report.txt.
Private Function SheetReportPath(folder As String, sheetName As String) As String
    If sheetName = "" Then
        SheetReportPath = folder & "\extract_report.txt"
        Exit Function
    End If
    Dim part As String, bad As Variant
    part = sheetName
    ' Sheet names may contain characters Windows file names can't (Excel already forbids \ / : ? * [ ]).
    For Each bad In Array("""", "<", ">", "|")
        part = Replace(part, bad, "_")
    Next
    SheetReportPath = folder & "\" & part & "_report.txt"
End Function

' orcaFolder: this workbook's ORCA folder ("" if none chosen), also searched for _orca.out results.
' reactants: "6,10", "0" or "" (not asked: no --reactants, the DH columns are left alone).
Private Function PythonCommand(pythonPath As String, script As String, target As Workbook, sheetName As String, _
                               logFolder As String, overwrite As Boolean, report As String, inPlace As Boolean, _
                               orcaFolder As String, reactants As String) As String
    PythonCommand = Q(WindowlessPython(pythonPath)) & " " & Q(script) & _
                    " --workbook " & Q(target.FullName) & _
                    IIf(sheetName = "", "", " --sheet " & Q(sheetName)) & _
                    " --logs " & Q(logFolder) & " --overwrite " & IIf(overwrite, "true", "false") & _
                    IIf(orcaFolder = "", "", " --orca-folder " & Q(orcaFolder)) & _
                    IIf(reactants = "", "", " --reactants " & Q(reactants)) & _
                    IIf(inPlace, " --in-place", "") & _
                    " --report " & Q(report)
End Function

' Runs the command, then returns its exit code and the report summary (or why there is none).
Private Function RunPython(cmd As String, report As String, ByRef summary As String, _
                           Optional status As String = "Lab Tools: extracting data from Gaussian log files...") As Long
    Application.StatusBar = status
    RunPython = RunAndWait(cmd)
    ClearStatusBar
    If Fso.FileExists(report) Then
        summary = SummaryOf(ReadUtf8(report))
    Else
        summary = "Python did not write a report (exit code " & RunPython & ")." & vbCrLf & _
                  "Command:" & vbCrLf & cmd
    End If
End Function

' ===== helpers =====
Private Function ReadyToRun(ByRef wb As Workbook) As Boolean
    If Not Application.ActiveProtectedViewWindow Is Nothing Then
        MsgBox "This workbook is open in Protected View." & vbCrLf & _
               "Click 'Enable Editing' in the yellow bar, then try again.", vbExclamation, "Lab Tools"
        Exit Function
    End If
    If ActiveWorkbook Is Nothing Then
        MsgBox "Open a workbook first.", vbExclamation, "Lab Tools"
        Exit Function
    End If
    Set wb = ActiveWorkbook
    If wb.Path = "" Then
        MsgBox "Save this workbook first, then click Extract Data again.", vbExclamation, "Lab Tools"
        Exit Function
    End If
    ReadyToRun = True
End Function

' Waits with DoEvents so Python can talk to Excel while the macro is running.
' Each call from Python arrives as a window message, so the loop sleeps until a message comes (or 50 ms pass) and handles
' it at once. A fixed Sleep made every call wait for the next timer tick (~15 ms): about 60 s per run instead of seconds.
Private Function RunAndWait(cmd As String) As Long
    Dim proc As Object
    On Error Resume Next
    Set proc = CreateObject("WScript.Shell").Exec(cmd)
    If Err.Number <> 0 Then
        RunAndWait = -1
        Exit Function
    End If
    On Error GoTo 0
#If VBA7 Then
    Dim noHandles As LongPtr
#Else
    Dim noHandles As Long
#End If
    Do While proc.Status = 0
        DoEvents
        MsgWaitForMultipleObjectsEx 0, noHandles, 50, QS_ALLINPUT, MWMO_INPUTAVAILABLE
    Loop
    RunAndWait = proc.ExitCode
End Function

Private Function LoadConfig(ByRef pythonPath As String, ByRef scriptFolder As String, _
                            showMessages As Boolean) As Boolean
    Dim filePath As String
    filePath = ConfigPath()
    If Not Fso.FileExists(filePath) Then
        Notify "Missing " & filePath & vbCrLf & "Copy config.json next to LabTools.xlam (see README.md).", _
               vbCritical, showMessages
        Exit Function
    End If
    Dim json As String
    json = ReadUtf8(filePath)
    pythonPath = JsonValue(json, "python_path")
    scriptFolder = JsonValue(json, "script_folder")
    If pythonPath = "" Or scriptFolder = "" Then
        Notify "config.json must contain python_path and script_folder.", vbCritical, showMessages
        Exit Function
    End If
    If Not Fso.FileExists(pythonPath) Then
        Notify "Python not found at " & pythonPath & vbCrLf & "Fix python_path in " & filePath, vbCritical, showMessages
        Exit Function
    End If
    LoadConfig = True
End Function

Private Function ConfigPath() As String
    ConfigPath = ThisWorkbook.Path & "\" & CONFIG_FILE
End Function

Private Function JsonValue(json As String, key As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = """" & key & """\s*:\s*""((?:[^""\\]|\\.)*)"""
    If re.Test(json) Then
        JsonValue = re.Execute(json)(0).SubMatches(0)
        JsonValue = Replace(JsonValue, "\\", "\")
        JsonValue = Replace(JsonValue, "\/", "/")
    End If
End Function

Private Function WindowlessPython(pythonPath As String) As String
    Dim candidate As String
    candidate = Fso.BuildPath(Fso.GetParentFolderName(pythonPath), "pythonw.exe")
    If Fso.FileExists(candidate) Then
        WindowlessPython = candidate
    Else
        WindowlessPython = pythonPath
    End If
End Function

' The log folder is remembered per workbook on this computer (Windows registry), so the workbook is never modified.
Private Function GetLogFolder(wb As Workbook) As String
    GetLogFolder = GetSetting(APP_NAME, "LogFolders", wb.FullName, "")
    If GetLogFolder <> "" Then
        If Not Fso.FolderExists(GetLogFolder) Then GetLogFolder = ""
    End If
End Function

Private Sub SetLogFolder(wb As Workbook, folder As String)
    SaveSetting APP_NAME, "LogFolders", wb.FullName, folder
End Sub

' Asks for this workbook's log folder. Unless explain is False (the Log Folder button), a pop-up first says what is
' wanted: a folder picker shows only folders, never the .log files, so on its own it left people unsure what to pick.
' The picker starts in the last log folder chosen on this computer.
Private Function PickLogFolder(wb As Workbook, Optional explain As Boolean = True) As String
    If explain Then
        If Ask("Lab Tools - choose the log folder", _
               "Lab Tools needs to know where the Gaussian .log files of this workbook are." & vbCrLf & _
               "Workbook: " & wb.Name & vbCrLf & vbCrLf & _
               "In the next window, open the folder that holds the .log files (for example logs) and click " & _
               """Use this folder"". The window shows only folders, not the .log files themselves; that's normal. " & _
               "The folder's subfolders are searched too, so a folder above several log folders also works." & _
               vbCrLf & vbCrLf & _
               "This is asked once per workbook. The Log Folder button on the Lab Tools tab changes it later.", _
               "Choose the log folder", , True) = 0 Then Exit Function
    End If
    Dim last As String
    last = GetSetting(APP_NAME, "Last", "LogFolder", "")
    With Application.FileDialog(MSO_FOLDER_PICKER)
        .Title = "Lab Tools: open the folder that holds the Gaussian .log files, then click Use this folder"
        .ButtonName = "Use this folder"
        .AllowMultiSelect = False
        If last <> "" Then
            If Fso.FolderExists(last) Then .InitialFileName = last & "\"
        End If
        If .Show <> -1 Then Exit Function
        PickLogFolder = .SelectedItems(1)
    End With
    SetLogFolder wb, PickLogFolder
    SaveSetting APP_NAME, "Last", "LogFolder", PickLogFolder
End Function

' The AP folder: where Make AP Inputs last put this workbook's _1_3.gjf inputs. Extract AP reads the _1_3.log results
' from it. Remembered per workbook on this computer, like the log folder.
Private Function GetApFolder(wb As Workbook) As String
    GetApFolder = GetSetting(APP_NAME, "ApFolders", wb.FullName, "")
    If GetApFolder <> "" Then
        If Not Fso.FolderExists(GetApFolder) Then GetApFolder = ""
    End If
End Function

' Where ORCA inputs go, remembered per workbook on this computer like the log folder, but chosen separately.
Private Function GetOrcaFolder(wb As Workbook) As String
    GetOrcaFolder = GetSetting(APP_NAME, "OrcaFolders", wb.FullName, "")
    If GetOrcaFolder <> "" Then
        If Not Fso.FolderExists(GetOrcaFolder) Then GetOrcaFolder = ""
    End If
End Function

Private Function PickOrcaFolder(wb As Workbook) As String
    With Application.FileDialog(MSO_FOLDER_PICKER)
        .Title = "Choose where the ORCA input files go (the log folder's subfolders, each with Orca\Output, are made there)"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Function
        PickOrcaFolder = .SelectedItems(1)
    End With
    SaveSetting APP_NAME, "OrcaFolders", wb.FullName, PickOrcaFolder
End Function

' Where the inputs go, in words: folder "" (nothing chosen) is the default, an Orca folder next to each log.
Private Function OrcaDestination(folder As String) As String
    If folder = "" Then
        OrcaDestination = "an Orca folder next to each log"
    Else
        OrcaDestination = folder & "  (same subfolders as the log folder, each with an Orca folder)"
    End If
End Function

Private Function OrcaReportPath(folder As String, sheetName As String) As String
    OrcaReportPath = Replace(SheetReportPath(folder, sheetName), "_report.txt", "_orca_inputs_report.txt")
End Function

' <workbook folder>\<name>_extracted_MMDD, with _2, _3 ... added if that folder already exists.
' Re-running on an extracted copy (<base>_extracted_MMDD[_N]\<same name>.xlsx) puts the new folder next to the old
' one and names it after <base>, instead of nesting it and doubling the name.
Private Function NewOutputFolder(wb As Workbook) As String
    Dim base As String, parent As String, stem As String, n As Long
    base = Fso.GetBaseName(wb.Name)
    parent = wb.Path
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^(.+)_extracted_\d{4}(_\d+)?$"
    re.IgnoreCase = True
    If re.Test(base) Then
        If LCase(Fso.GetFileName(wb.Path)) = LCase(base) Then parent = Fso.GetParentFolderName(wb.Path)
        base = re.Execute(base)(0).SubMatches(0)
    End If
    stem = parent & "\" & base & "_extracted_" & Format(Now, "mmdd")
    NewOutputFolder = stem
    n = 1
    Do While Fso.FolderExists(NewOutputFolder)
        n = n + 1
        NewOutputFolder = stem & "_" & n
    Loop
End Function

' Everything above the first "---" section of the report.
Private Function SummaryOf(reportText As String) As String
    Dim text As String
    text = Replace(reportText, vbCrLf, vbLf)
    Dim pos As Long
    pos = InStr(text, vbLf & "---")
    If pos > 0 Then text = Left(text, pos - 1)
    SummaryOf = Replace(text, vbLf, vbCrLf)
End Function

Private Function ReadUtf8(filePath As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadUtf8 = stream.ReadText
    stream.Close
End Function

Private Function Fso() As Object
    Static cached As Object
    If cached Is Nothing Then Set cached = CreateObject("Scripting.FileSystemObject")
    Set Fso = cached
End Function

Private Function Q(text As String) As String
    Q = """" & text & """"
End Function

' Shown in the wide LabToolsAsk window (MsgBox is too narrow for the report summary); the title says if it's a problem.
Private Sub Notify(message As String, style As VbMsgBoxStyle, showMessages As Boolean)
    If showMessages Then
        Ask IIf(style = vbInformation, "Lab Tools", "Lab Tools - problem"), message, "OK"
    Else
        Debug.Print message
    End If
End Sub
