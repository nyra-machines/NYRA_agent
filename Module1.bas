Attribute VB_Name = "Module1"
Const GROQ_MODEL As String = "openai/gpt-oss-20b"
Const APP_NAME As String = "Nyra machines"
Const DEBUG_MODE As Boolean = False ' Change to True to show the AI Raw Reply popup

' ---------------------------------------------------------
' 0a. Opens the permanent floating Chat window (vbModeless)
' ---------------------------------------------------------
Public Sub OpenAIChat()
    UserForm1.Show vbModeless
End Sub

' ---------------------------------------------------------
' 0b. Opens the Chat window from the custom Ribbon button (.xlam)
' ---------------------------------------------------------
Public Sub OpenAIChat_Ribbon(control As IRibbonControl)
    UserForm1.Show vbModeless
End Sub

' ---------------------------------------------------------
' 1. Function for use inside cells: =AI("your question")
' ---------------------------------------------------------
Public Function AI(ByVal prompt As String) As String
    If Trim(prompt) = "" Then
        AI = ""
        Exit Function
    End If
    AI = CallGroqAPI(prompt)
End Function

' ---------------------------------------------------------
' 2. Called directly from the floating Chat window (UserForm1)
' ---------------------------------------------------------
Public Function AskAI_FromChat(ByVal userPrompt As String) As String
    AskAI_FromChat = ExecuteAIRequest(userPrompt)
End Function

' ---------------------------------------------------------
' 3. Classic InputBox Macro
' ---------------------------------------------------------
Public Sub AskAI_Excel()
    Dim userPrompt As String
    userPrompt = InputBox("Give any command in natural language (e.g. fill the pink table with flowers):", "AI Assistant")
    If Trim(userPrompt) = "" Then Exit Sub
    Dim res As String
    res = ExecuteAIRequest(userPrompt)
    If res <> "" Then MsgBox res, vbInformation, "AI Assistant"
End Sub

' ---------------------------------------------------------
' 4. Core AI Execution Engine (Full Power + Context Scan + Debug Mode)
' ---------------------------------------------------------
Public Function ExecuteAIRequest(ByVal userPrompt As String) As String
    Dim apiKey As String
    Dim sysInstruction As String
    Dim reply As String
    Dim lines() As String
    Dim parts() As String
    Dim i As Long
    Dim currentLine As String
    Dim cmd As String
    Dim actionCount As Long
    Dim errorLog As String
    Dim notes As String
    Dim sheetInfo As String
    
    If Trim(userPrompt) = "" Then Exit Function
    
    apiKey = GetOrAskAPIKey()
    If apiKey = "" Then
        ExecuteAIRequest = "No API Key set."
        Exit Function
    End If
    
    If LCase(Trim(userPrompt)) = "undo" Then
        Undo_AI
        ExecuteAIRequest = "Last action undone."
        Exit Function
    End If
    
    SaveBackupSheet
    Application.StatusBar = "AI is scanning sheet and thinking..."
    DoEvents
    
    sheetInfo = GetSheetContext()
    
    sysInstruction = "You are an autonomous Excel AI assistant. " & sheetInfo & _
                     "The user speaks in natural language (Greeklish, Greek, or English). " & _
                     "Convert their request into ONE OR MORE action lines, strictly ONE command per line, using ONLY these exact formats:" & vbLf & _
                     "1) CELL|VALUE  -> set cell value or English Excel formula (e.g. A1|Sales or B6|=SUM(B1:B5))" & vbLf & _
                     "2) FILL|RANGE|FORMULA  -> fill value/formula down a range (e.g. FILL|F7:F12|support or FILL|B2:B10|=LN(A2))" & vbLf & _
                     "3) LOOP_UNTIL|START_CELL|FORMULA_TEMPLATE|MAX_VAL  -> fill down replacing {i} with 1,2,3... (or {n} with 0,1,2...). Stop when value > MAX_VAL." & vbLf & _
                     "4) BG|RANGE|COLOR  -> background color using hex code (e.g. BG|A1:C1|#FFC0CB)" & vbLf & _
                     "5) FONT|RANGE|COLOR  -> font color using hex code" & vbLf & _
                     "6) BOLD|RANGE|TRUE  -> bold text" & vbLf & _
                     "7) ITALIC|RANGE|TRUE  -> italic text" & vbLf & _
                     "8) UNDERLINE|RANGE|TRUE  -> underline text" & vbLf & _
                     "9) SIZE|RANGE|NUMBER  -> font size" & vbLf & _
                     "10) ALIGN|RANGE|DIRECTION  -> left, center, or right" & vbLf
                     
    sysInstruction = sysInstruction & _
                     "11) WRAP|RANGE|TRUE  -> wrap text inside cells" & vbLf & _
                     "12) NUMBER_FORMAT|RANGE|FORMAT  -> Excel number format (e.g. 0.0% or #,##0.00)" & vbLf & _
                     "13) BORDER|RANGE  -> add borders" & vbLf & _
                     "14) MERGE|RANGE  -> merge and center cells" & vbLf & _
                     "15) UNMERGE|RANGE  -> unmerge cells" & vbLf & _
                     "16) SORT|RANGE|KEY_CELL|DIR  -> sort range by KEY_CELL, DIR is asc or desc" & vbLf & _
                     "17) CHART|RANGE|TYPE|TITLE  -> create chart; TYPE is column, bar, line, or pie" & vbLf & _
                     "18) CLEAR|RANGE  -> clear cell contents" & vbLf & _
                     "19) ADD_SHEET|NAME  -> add new worksheet with NAME" & vbLf & _
                     "20) FILTER|RANGE  -> enable AutoFilter on RANGE" & vbLf & _
                     "21) FREEZE|CELL  -> freeze panes at CELL (e.g. FREEZE|A2 freezes row 1)" & vbLf
                     
    sysInstruction = sysInstruction & _
                     "22) DELETE_ROW|ROW_NUM  -> delete row (e.g. DELETE_ROW|5)" & vbLf & _
                     "23) DELETE_COL|COL_LETTER  -> delete column (e.g. DELETE_COL|C)" & vbLf & _
                     "24) COL_WIDTH|COL_LETTER|WIDTH  -> set column width (e.g. COL_WIDTH|A|25)" & vbLf & _
                     "25) ROW_HEIGHT|ROW_NUM|HEIGHT  -> set row height (e.g. ROW_HEIGHT|1|30)" & vbLf & _
                     "26) COND_FORMAT|RANGE|OP|VAL|COLOR  -> conditional formatting; OP is <, >, =, <=, or >= (e.g. COND_FORMAT|B2:B20|<|50|#FF6666)" & vbLf & _
                     "27) DROPDOWN|RANGE|ITEM1,ITEM2,...  -> create dropdown list (e.g. DROPDOWN|C2:C10|Yes,No,Pending)" & vbLf & _
                     "28) NOTE|MESSAGE  -> brief note ONLY if needed." & vbLf
                     
    sysInstruction = sysInstruction & _
                     "CHECKLIST RULE: Mentally list EVERY sub-task in the user's prompt. Output a SEPARATE action line for EACH sub-task. NEVER skip middle instructions. Use English Excel function names and commas ',' (never semicolons ';'). If the user refers to colored cells (e.g. 'pink table'), use the scanned colored cells from the sheet context above." & vbLf & _
                     "EXAMPLE: 'Make pink 3x3 at A1, col1 support, merge D1:E1 put sqrt(9), start D5 log9 until > 3':" & vbLf & _
                     "BG|A1:C3|#FFC0CB" & vbLf & _
                     "FILL|A1:A3|support" & vbLf & _
                     "MERGE|D1:E1" & vbLf & _
                     "D1|=SQRT(9)" & vbLf & _
                     "LOOP_UNTIL|D5|=LOG(9^{i},10)|3" & vbLf & _
                     "Output ONLY command lines. No markdown or explanations. User request: "
    
    reply = Trim(CallGroqAPI(sysInstruction & userPrompt))
    
    ' --- Permanent Debug Popup (toggle DEBUG_MODE at top) ---
    If DEBUG_MODE Then
        MsgBox reply, vbInformation, "AI Raw Reply (Debug)"
    End If
    
    If InStr(1, reply, "|") > 0 Then
        reply = Replace(reply, vbCrLf, vbLf)
        reply = Replace(reply, vbCr, vbLf)
        lines = Split(reply, vbLf)
        actionCount = 0
        errorLog = ""
        notes = ""
        Application.ScreenUpdating = False
        On Error Resume Next
        For i = LBound(lines) To UBound(lines)
            Err.Clear
            currentLine = Trim(lines(i))
            If InStr(1, currentLine, "|") > 0 Then
                parts = Split(currentLine, "|")
                cmd = UCase(Trim(parts(0)))
                
                Select Case cmd
                    Case "NOTE"
                        If UBound(parts) >= 1 Then
                            notes = notes & Trim(Mid(currentLine, InStr(1, currentLine, "|") + 1)) & " "
                        End If
                    Case "LOOP_UNTIL"
                        If UBound(parts) >= 3 Then
                            RunLoopUntil Trim(parts(1)), Trim(parts(2)), CDbl(Val(Trim(parts(3))))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "FILL"
                        If UBound(parts) >= 2 Then
                            Dim fillRange As Range, firstVal As String
                            Set fillRange = Range(Trim(parts(1)))
                            firstVal = Trim(Mid(currentLine, InStr(InStr(1, currentLine, "|") + 1, currentLine, "|") + 1))
                            If Left(firstVal, 1) = "=" Then
                                fillRange.Cells(1, 1).Formula = Replace(firstVal, ";", ",")
                            Else
                                fillRange.Cells(1, 1).Value = firstVal
                            End If
                            If fillRange.Rows.Count > 1 Or fillRange.Columns.Count > 1 Then
                                fillRange.Cells(1, 1).AutoFill Destination:=fillRange
                            End If
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "BG"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).Interior.Color = ParseColor(Trim(parts(2)))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "FONT"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).Font.Color = ParseColor(Trim(parts(2)))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "BOLD"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).Font.Bold = (UCase(Trim(parts(2))) = "TRUE")
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "ITALIC"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).Font.Italic = (UCase(Trim(parts(2))) = "TRUE")
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "UNDERLINE"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).Font.Underline = IIf(UCase(Trim(parts(2))) = "TRUE", xlUnderlineStyleSingle, xlUnderlineStyleNone)
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "SIZE"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).Font.Size = Val(Trim(parts(2)))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "ALIGN"
                        If UBound(parts) >= 2 Then
                            Select Case LCase(Trim(parts(2)))
                                Case "center": Range(Trim(parts(1))).HorizontalAlignment = xlCenter
                                Case "right": Range(Trim(parts(1))).HorizontalAlignment = xlRight
                                Case Else: Range(Trim(parts(1))).HorizontalAlignment = xlLeft
                            End Select
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "WRAP"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).WrapText = (UCase(Trim(parts(2))) = "TRUE")
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "NUMBER_FORMAT"
                        If UBound(parts) >= 2 Then
                            Range(Trim(parts(1))).NumberFormat = Trim(parts(2))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "BORDER"
                        If UBound(parts) >= 1 Then
                            Range(Trim(parts(1))).Borders.LineStyle = xlContinuous
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "MERGE"
                        If UBound(parts) >= 1 Then
                            Application.DisplayAlerts = False
                            Range(Trim(parts(1))).Merge
                            Range(Trim(parts(1))).HorizontalAlignment = xlCenter
                            Range(Trim(parts(1))).VerticalAlignment = xlCenter
                            Application.DisplayAlerts = True
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "UNMERGE"
                        If UBound(parts) >= 1 Then
                            Range(Trim(parts(1))).UnMerge
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "SORT"
                        If UBound(parts) >= 3 Then
                            Dim sortDir As XlSortOrder
                            sortDir = IIf(LCase(Trim(parts(3))) = "desc", xlDescending, xlAscending)
                            Range(Trim(parts(1))).Sort Key1:=Range(Trim(parts(2))), Order1:=sortDir, Header:=xlGuess
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "CLEAR"
                        If UBound(parts) >= 1 Then
                            Range(Trim(parts(1))).ClearContents
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "CHART"
                        If UBound(parts) >= 2 Then
                            CreateExcelChart Trim(parts(1)), LCase(Trim(parts(2))), IIf(UBound(parts) >= 3, Trim(parts(3)), "Chart")
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "ADD_SHEET"
                        If UBound(parts) >= 1 Then
                            Dim newWs As Worksheet
                            Set newWs = ActiveWorkbook.Sheets.Add(After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count))
                            newWs.Name = Left(Trim(parts(1)), 31)
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "FILTER"
                        If UBound(parts) >= 1 Then
                            Range(Trim(parts(1))).AutoFilter
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "FREEZE"
                        If UBound(parts) >= 1 Then
                            ActiveWindow.FreezePanes = False
                            Range(Trim(parts(1))).Select
                            ActiveWindow.FreezePanes = True
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "DELETE_ROW"
                        If UBound(parts) >= 1 Then
                            ActiveSheet.Rows(Val(Trim(parts(1)))).Delete
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "DELETE_COL"
                        If UBound(parts) >= 1 Then
                            ActiveSheet.Columns(Trim(parts(1))).Delete
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "COL_WIDTH"
                        If UBound(parts) >= 2 Then
                            ActiveSheet.Columns(Trim(parts(1))).ColumnWidth = Val(Trim(parts(2)))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "ROW_HEIGHT"
                        If UBound(parts) >= 2 Then
                            ActiveSheet.Rows(Val(Trim(parts(1)))).RowHeight = Val(Trim(parts(2)))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "COND_FORMAT"
                        If UBound(parts) >= 4 Then
                            AddCondFormat Trim(parts(1)), Trim(parts(2)), Trim(parts(3)), Trim(parts(4))
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case "DROPDOWN"
                        If UBound(parts) >= 2 Then
                            With Range(Trim(parts(1))).Validation
                                .Delete
                                .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=Trim(parts(2))
                                .IgnoreBlank = True
                                .InCellDropdown = True
                            End With
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                    Case Else
                        If UBound(parts) >= 1 Then
                            Dim targetCell As String, targetVal As String
                            targetCell = Trim(parts(0))
                            targetVal = Trim(Mid(currentLine, InStr(1, currentLine, "|") + 1))
                            If Left(targetVal, 1) = "=" Then
                                Range(targetCell).Formula = Replace(targetVal, ";", ",")
                            Else
                                Range(targetCell).Value = targetVal
                            End If
                            If Err.Number = 0 Then actionCount = actionCount + 1 Else errorLog = errorLog & currentLine & " -> " & Err.Description & vbCrLf
                        End If
                End Select
            End If
        Next i
        
        ActiveSheet.Columns.AutoFit
        On Error GoTo 0
        Application.ScreenUpdating = True
        Application.StatusBar = False
        
        If DEBUG_MODE And errorLog <> "" Then
            MsgBox "Some lines failed:" & vbCrLf & errorLog, vbExclamation, "VBA Execution Errors"
        End If
        
        If actionCount > 0 Then
            ExecuteAIRequest = "Done! (" & actionCount & " actions executed)" & IIf(notes <> "", vbCrLf & "Note: " & Trim(notes), "")
            Exit Function
        End If
    End If
    
    Application.StatusBar = False
    ExecuteAIRequest = reply
End Function

' ---------------------------------------------------------
' Helper: Scans UsedRange for filled & colored cells
' ---------------------------------------------------------
Private Function GetSheetContext() As String
    On Error Resume Next
    Dim ur As Range, c As Range
    Dim coloredList As String, dataSample As String
    Dim colorCount As Long, dataCount As Long
    
    Set ur = ActiveSheet.UsedRange
    GetSheetContext = "ActiveSheet UsedRange: " & ur.Address(False, False) & ", ActiveCell: " & ActiveCell.Address(False, False) & ". "
    
    If ur.Cells.Count > 500 Then Exit Function
    
    For Each c In ur.Cells
        If c.Interior.ColorIndex <> xlNone And c.Interior.Color <> vbWhite Then
            If colorCount < 40 Then
                coloredList = coloredList & c.Address(False, False) & "(" & ColorToHex(c.Interior.Color) & ") "
                colorCount = colorCount + 1
            End If
        End If
        If Not IsEmpty(c.Value) Then
            If dataCount < 25 Then
                dataSample = dataSample & c.Address(False, False) & "=" & Left(CStr(c.Value), 15) & " "
                dataCount = dataCount + 1
            End If
        End If
    Next c
    
    If coloredList <> "" Then GetSheetContext = GetSheetContext & "Colored cells: " & Trim(coloredList) & ". "
    If dataSample <> "" Then GetSheetContext = GetSheetContext & "Sample data: " & Trim(dataSample) & ". "
    On Error GoTo 0
End Function

Private Function ColorToHex(ByVal clr As Long) As String
    Dim r As Long, g As Long, b As Long
    r = clr And 255
    g = (clr \ 256) And 255
    b = (clr \ 65536) And 255
    ColorToHex = "#" & Right("0" & Hex(r), 2) & Right("0" & Hex(g), 2) & Right("0" & Hex(b), 2)
End Function

' ---------------------------------------------------------
' Helper: Conditional Formatting
' ---------------------------------------------------------
Private Sub AddCondFormat(ByVal rngAddr As String, ByVal opStr As String, ByVal valStr As String, ByVal colorStr As String)
    Dim rng As Range
    Dim opXl As XlFormatConditionOperator
    Dim fc As FormatCondition
    
    Set rng = Range(rngAddr)
    Select Case Trim(opStr)
        Case "<": opXl = xlLess
        Case "<=": opXl = xlLessEqual
        Case ">": opXl = xlGreater
        Case ">=": opXl = xlGreaterEqual
        Case "=": opXl = xlEqual
        Case Else: opXl = xlEqual
    End Select
    
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=opXl, Formula1:=valStr)
    fc.Interior.Color = ParseColor(colorStr)
End Sub

' ---------------------------------------------------------
' Smart Loop Helper: Greek/English Safe + Error Protection
' ---------------------------------------------------------
Private Sub RunLoopUntil(ByVal startCellAddr As String, ByVal formulaTemplate As String, ByVal maxVal As Double)
    Dim rng As Range
    Dim stepIndex As Long
    Dim currentFormula As String
    Dim valResult As Variant
    
    Set rng = Range(startCellAddr)
    stepIndex = 1
    
    Do While stepIndex <= 500
        currentFormula = Replace(formulaTemplate, "{i}", CStr(stepIndex))
        currentFormula = Replace(currentFormula, "{n}", CStr(stepIndex - 1))
        
        If Left(currentFormula, 1) = "=" Then
            rng.Formula = Replace(currentFormula, ";", ",")
        Else
            rng.Value = currentFormula
        End If
        
        valResult = rng.Value
        If IsError(valResult) Then Exit Do
        
        If IsNumeric(valResult) Then
            If CDbl(valResult) > maxVal Then
                rng.ClearContents
                Exit Do
            End If
        End If
        
        Set rng = rng.Offset(1, 0)
        stepIndex = stepIndex + 1
    Loop
End Sub

' ---------------------------------------------------------
' 5. Undo Macro
' ---------------------------------------------------------
Public Sub Undo_AI()
    On Error GoTo NoBackup
    Dim wsTarget As Worksheet, wsBackup As Worksheet
    Set wsTarget = ActiveSheet
    Set wsBackup = ThisWorkbook.Sheets("_AI_UNDO_BACKUP")
    
    Application.ScreenUpdating = False
    wsTarget.Cells.Clear
    wsBackup.Cells.Copy Destination:=wsTarget.Cells(1, 1)
    wsTarget.Columns.AutoFit
    Application.ScreenUpdating = True
    MsgBox "Last AI action has been undone!", vbInformation, "AI Assistant"
    Exit Sub
NoBackup:
    Application.ScreenUpdating = True
    MsgBox "No previous backup found to undo.", vbExclamation, "AI Assistant"
End Sub

' ---------------------------------------------------------
' 6. API Key Management
' ---------------------------------------------------------
Public Sub AI_ChangeKey()
    Dim newKey As String
    newKey = InputBox("Enter your Groq API Key (starts with gsk_...):", "AI Setup")
    If Trim(newKey) <> "" Then
        SaveSetting APP_NAME, "Settings", "ApiKey", Trim(newKey)
        MsgBox "API Key saved successfully!", vbInformation, "AI Assistant"
    End If
End Sub

Private Function GetOrAskAPIKey() As String
    Dim k As String
    k = GetSetting(APP_NAME, "Settings", "ApiKey", "")
    If Trim(k) = "" Then
        k = InputBox("Welcome! Please enter your Groq API Key once (starts with gsk_...):", "AI First-Time Setup")
        If Trim(k) <> "" Then
            SaveSetting APP_NAME, "Settings", "ApiKey", Trim(k)
        End If
    End If
    GetOrAskAPIKey = Trim(k)
End Function

Private Sub SaveBackupSheet()
    On Error Resume Next
    Dim wsSource As Worksheet, wsBackup As Worksheet
    Set wsSource = ActiveSheet
    
    Set wsBackup = ThisWorkbook.Sheets("_AI_UNDO_BACKUP")
    If wsBackup Is Nothing Then
        Set wsBackup = ThisWorkbook.Sheets.Add
        wsBackup.Name = "_AI_UNDO_BACKUP"
        wsBackup.Visible = xlSheetVeryHidden
    End If
    
    wsBackup.Cells.Clear
    wsSource.Cells.Copy Destination:=wsBackup.Cells(1, 1)
    Application.CutCopyMode = False
    On Error GoTo 0
End Sub

Private Function ParseColor(ByVal c As String) As Long
    c = LCase(Trim(c))
    Select Case c
        Case "red": ParseColor = RGB(255, 102, 102)
        Case "green": ParseColor = RGB(144, 238, 144)
        Case "lightgreen": ParseColor = RGB(204, 255, 204)
        Case "blue": ParseColor = RGB(100, 149, 237)
        Case "lightblue": ParseColor = RGB(173, 216, 230)
        Case "yellow": ParseColor = RGB(255, 255, 0)
        Case "lightyellow": ParseColor = RGB(255, 255, 204)
        Case "orange": ParseColor = RGB(255, 165, 0)
        Case "purple": ParseColor = RGB(200, 162, 200)
        Case "pink": ParseColor = RGB(255, 192, 203)
        Case "lightpink": ParseColor = RGB(255, 224, 235)
        Case "hotpink", "magenta": ParseColor = RGB(255, 105, 180)
        Case "brown": ParseColor = RGB(165, 42, 42)
        Case "cyan", "teal": ParseColor = RGB(0, 128, 128)
        Case "gold": ParseColor = RGB(255, 215, 0)
        Case "beige": ParseColor = RGB(245, 245, 220)
        Case "black": ParseColor = RGB(0, 0, 0)
        Case "white": ParseColor = RGB(255, 255, 255)
        Case "gray", "grey": ParseColor = RGB(211, 211, 211)
        Case Else
            If Left(c, 1) = "#" And Len(c) = 7 Then
                ParseColor = RGB(CLng("&H" & Mid(c, 2, 2)), CLng("&H" & Mid(c, 4, 2)), CLng("&H" & Mid(c, 6, 2)))
            Else
                ParseColor = RGB(255, 255, 204)
            End If
    End Select
End Function

Private Sub CreateExcelChart(ByVal dataRange As String, ByVal chartTypeStr As String, ByVal chartTitle As String)
    Dim chObj As ChartObject
    Dim chType As XlChartType
    
    Select Case chartTypeStr
        Case "pie": chType = xlPie
        Case "line": chType = xlLine
        Case "bar": chType = xlBarClustered
        Case Else: chType = xlColumnClustered
    End Select
    
    Set chObj = ActiveSheet.ChartObjects.Add(Left:=250, Width:=420, Top:=20, Height:=260)
    With chObj.Chart
        .SetSourceData Source:=Range(dataRange)
        .ChartType = chType
        .HasTitle = True
        .chartTitle.Text = chartTitle
    End With
End Sub

Private Function CallGroqAPI(ByVal prompt As String) As String
    On Error GoTo ErrHandler
    Dim apiKey As String
    apiKey = GetOrAskAPIKey()
    If apiKey = "" Then
        CallGroqAPI = "Error: No API Key set."
        Exit Function
    End If
    
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    
    Dim url As String
    url = "https://api.groq.com/openai/v1/chat/completions"
    
    Dim safePrompt As String
    safePrompt = Replace(prompt, "\", "\\")
    safePrompt = Replace(safePrompt, """", "\""")
    safePrompt = Replace(safePrompt, vbCrLf, "\n")
    safePrompt = Replace(safePrompt, vbLf, "\n")
    safePrompt = Replace(safePrompt, vbCr, "\n")
    
    Dim body As String
    body = "{""model"":""" & GROQ_MODEL & """,""messages"":[{""role"":""user"",""content"":""" & safePrompt & """}]}"
    
    http.Open "POST", url, False
    http.setRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.setRequestHeader "Authorization", "Bearer " & apiKey
    http.Send body
    
    If http.Status = 200 Then
        CallGroqAPI = ExtractContent(http.responseText)
    Else
        CallGroqAPI = "API Error (" & http.Status & "): " & http.responseText
    End If
    Exit Function

ErrHandler:
    CallGroqAPI = "Connection Error: " & Err.Description
End Function

Private Function ExtractContent(ByVal json As String) As String
    Dim startKey As String
    startKey = """content"":"""
    Dim pos As Long
    pos = InStr(1, json, startKey)
    If pos = 0 Then
        ExtractContent = "No reply found."
        Exit Function
    End If
    
    pos = pos + Len(startKey)
    Dim result As String
    Dim i As Long, ch As String, nextCh As String
    
    For i = pos To Len(json)
        ch = Mid(json, i, 1)
        If ch = "\" Then
            nextCh = Mid(json, i + 1, 1)
            If nextCh = "n" Then
                result = result & vbCrLf
                i = i + 1
            ElseIf nextCh = """" Then
                result = result & """"
                i = i + 1
            ElseIf nextCh = "\" Then
                result = result & "\"
                i = i + 1
            Else
                result = result & ch
            End If
        ElseIf ch = """" Then
            Exit For
        Else
            result = result & ch
        End If
    Next i
    ExtractContent = result
End Function