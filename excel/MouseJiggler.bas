' ======================================
' Mouse Jiggler / Keep-Alive Script
' ======================================
' Windows API Declarations
Private Declare PtrSafe Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
Private Declare PtrSafe Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As Long)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long

' Mouse event constants
Private Const MOUSEEVENTF_LEFTDOWN As Long = &H2
Private Const MOUSEEVENTF_LEFTUP As Long = &H4
Private Const MOUSEEVENTF_RIGHTDOWN As Long = &H8
Private Const MOUSEEVENTF_RIGHTUP As Long = &H10

' Cursor position structure
Public Type POINTAPI
    x As Long
    y As Long
End Type

' Configuration constants
Private Const MOUSE_MOVE_DISTANCE As Long = 100      ' Base pixels to move cursor (will be randomized)
Private Const MOUSE_MOVE_ITERATIONS As Long = 50     ' Number of movements (will be randomized)
Private Const UPDATE_INTERVAL_MS As Long = 250       ' Update frequency in milliseconds
Private Const DEFAULT_ACTIVATION_TIME As String = "12:01:00 AM"

' Randomization constants for human-like behavior
Private Const MIN_MOVE_DISTANCE As Long = 50         ' Minimum movement distance
Private Const MAX_MOVE_DISTANCE As Long = 150        ' Maximum movement distance
Private Const MIN_ITERATIONS As Long = 3             ' Minimum number of movement sequences
Private Const MAX_ITERATIONS As Long = 8             ' Maximum number of movement sequences
Private Const MIN_DELAY_MS As Long = 50              ' Minimum delay between actions
Private Const MAX_DELAY_MS As Long = 300             ' Maximum delay between actions
Private Const ACTIVATION_JITTER_PERCENT As Double = 0.05  ' +/- 5% randomization on activation time

' Main mouse movement and monitoring routine
Sub MouseMove()
    ' Variable declarations
    Dim ws As Worksheet
    Dim lngCurPos As POINTAPI
    Dim x1 As Long, y1 As Long      ' Current cursor position
    Dim x2 As Long, y2 As Long      ' Previous cursor position
    Dim i As Long, j As Long        ' Loop counters
    Dim StartTime As Double         ' Idle timer
    Dim StartTime1 As Double        ' Total runtime timer
    Dim SecondsElapsed As Double
    Dim SecondsToActivate As Long
    Dim MinutesElapsed As String
    Dim counter As Long             ' Activation counter
    Dim timeRemaining As Range
    
    ' Initialize worksheet reference
    Set ws = Worksheets("Sheet1")
    
    ' Initialize timers and cursor position
    StartTime = Timer
    StartTime1 = Timer
    GetCursorPos lngCurPos
    x2 = lngCurPos.x
    y2 = lngCurPos.y
    counter = 0
    
    ' Setup worksheet UI
    Call InitializeWorksheet(ws)
    
    ' Get activation time from cell B7
    SecondsToActivate = GetActivationSeconds(ws)
    
    ' Set reference to time remaining cell for performance
    Set timeRemaining = ws.Range("B4")
    
    ' Initialize random seed
    Randomize Timer
    
    ' Main monitoring loop
    Do
        DoEvents
        
        ' Get current cursor position
        GetCursorPos lngCurPos
        x1 = lngCurPos.x
        y1 = lngCurPos.y
        
        ' Reset timer if cursor moved manually
        If x1 <> x2 Or y1 <> y2 Then
            StartTime = Timer
            timeRemaining.Interior.ColorIndex = xlNone
        End If
        
        ' Calculate elapsed time
        SecondsElapsed = Round(Timer - StartTime, 2)
        MinutesElapsed = Format(((Timer - StartTime) - 0.5) / 86400, "hh:mm:ss")
        
        ' Update display
        ws.Range("B1").Value = "X: " & lngCurPos.x & " Y: " & lngCurPos.y
        ws.Range("B2").Value = MinutesElapsed
        ws.Range("B3").Value = SecondsElapsed
        timeRemaining.Value = Format(((SecondsToActivate - SecondsElapsed) + 0.5) / 86400, "hh:mm:ss")
        ws.Range("B5").Value = counter
        ws.Range("B6").Value = Format(((Timer - StartTime1) - 0.5) / 86400, "hh:mm:ss")
        
        ' Update time remaining color/style based on urgency
        Call UpdateTimeRemainingStyle(timeRemaining, SecondsElapsed, SecondsToActivate)
        
        ' Trigger activation if time elapsed (with randomized timing)
        Dim activationThreshold As Double
        activationThreshold = SecondsToActivate * (1 + RandomDouble(-ACTIVATION_JITTER_PERCENT, ACTIVATION_JITTER_PERCENT))
        
        If SecondsElapsed >= activationThreshold Then
            Call PerformActivation(x1, y1, timeRemaining)
            StartTime = Timer
            counter = counter + 1
        End If
        
        ' Store current position for next iteration
        GetCursorPos lngCurPos
        x2 = lngCurPos.x
        y2 = lngCurPos.y
        
        ' Wait before next update (with slight randomization)
        Sleep UPDATE_INTERVAL_MS + RandomLong(-50, 50)
    Loop
End Sub

' Initialize worksheet layout and labels
Private Sub InitializeWorksheet(ws As Worksheet)
    ' Clear previous values
    ws.Range("B1:B6").Value = ""
    
    ' Set labels
    ws.Range("A1").Value = "Cursor Position"
    ws.Range("A2").Value = "Time Elapsed"
    ws.Range("A3").Value = "Seconds Elapsed"
    ws.Range("A4").Value = "Time Remaining"
    ws.Range("A5").Value = "Times Activated"
    ws.Range("A6").Value = "Total Run Time"
    ws.Range("A7").Value = "Time to Activate"
    
    ' Set formatting
    ws.Range("B4").Interior.ColorIndex = xlNone
    ws.Range("B7").Interior.ColorIndex = 6
    ws.Range("A1:B7").Borders.LineStyle = xlContinuous
    ws.Columns("A").ColumnWidth = 21
    ws.Columns("B").ColumnWidth = 15
    ws.Columns("B").HorizontalAlignment = xlCenter
    
    ' Set default activation time if empty
    If ws.Range("B7").Value = "" Then
        ws.Range("B7").Value = DEFAULT_ACTIVATION_TIME
    End If
    ws.Range("B7").NumberFormat = "hh:mm:ss"
End Sub

' Convert time string from cell B7 to seconds
Private Function GetActivationSeconds(ws As Worksheet) As Long
    Dim timeValue As Variant
    timeValue = ws.Range("B7").Value
    GetActivationSeconds = Hour(timeValue) * 3600 + Minute(timeValue) * 60 + Second(timeValue)
End Function

' Update the time remaining cell styling based on urgency level
Private Sub UpdateTimeRemainingStyle(rng As Range, SecondsElapsed As Double, SecondsToActivate As Long)
    Dim progress As Double
    progress = SecondsElapsed / SecondsToActivate
    
    ' Reset to defaults
    rng.Interior.ColorIndex = xlNone
    rng.Font.Color = RGB(0, 0, 255)
    
    ' Apply styling based on progress thresholds
    If progress >= 0.95 Then
        ' Critical: Flashing red/white
        If Int(SecondsElapsed) Mod 2 = 0 Then
            rng.Font.Color = RGB(255, 0, 0)
        Else
            rng.Interior.ColorIndex = 3
            rng.Font.Color = RGB(255, 255, 255)
        End If
    ElseIf progress >= 0.9 Then
        ' Very urgent: Red background
        rng.Interior.ColorIndex = 3
        rng.Font.Color = RGB(255, 255, 255)
    ElseIf progress >= 0.8 Then
        ' Urgent: Orange background
        rng.Interior.ColorIndex = 46
    ElseIf progress >= 0.7 Then
        ' Warning: Yellow background
        rng.Interior.ColorIndex = 6
    End If
End Sub

' ======================================
' RANDOMIZATION HELPER FUNCTIONS
' ======================================

' Generate random long integer between min and max (inclusive)
Private Function RandomLong(minVal As Long, maxVal As Long) As Long
    RandomLong = Int((maxVal - minVal + 1) * Rnd + minVal)
End Function

' Generate random double between min and max
Private Function RandomDouble(minVal As Double, maxVal As Double) As Double
    RandomDouble = (maxVal - minVal) * Rnd + minVal
End Function

' Generate random boolean with given probability (0 to 1)
Private Function RandomBool(Optional probability As Double = 0.5) As Boolean
    RandomBool = (Rnd < probability)
End Function

' ======================================
' MOUSE MOVEMENT PATTERNS
' ======================================

' Random circular movement
Private Sub MoveCircular(centerX As Long, centerY As Long, radius As Long)
    Dim angle As Double
    Dim steps As Long
    Dim i As Long
    
    steps = RandomLong(20, 40)
    For i = 0 To steps
        angle = (i / steps) * 2 * 3.14159265359
        SetCursorPos centerX + CLng(Cos(angle) * radius), centerY + CLng(Sin(angle) * radius)
        Sleep RandomLong(5, 15)
    Next i
End Sub

' Random figure-8 pattern
Private Sub MoveFigureEight(centerX As Long, centerY As Long, radius As Long)
    Dim angle As Double
    Dim steps As Long
    Dim i As Long
    Dim x As Long, y As Long
    
    steps = RandomLong(30, 50)
    For i = 0 To steps
        angle = (i / steps) * 4 * 3.14159265359
        x = centerX + CLng(Cos(angle) * radius)
        y = centerY + CLng(Sin(2 * angle) * radius * 0.5)
        SetCursorPos x, y
        Sleep RandomLong(5, 15)
    Next i
End Sub

' Random walk pattern
Private Sub MoveRandomWalk(startX As Long, startY As Long, numSteps As Long, maxStepSize As Long)
    Dim i As Long
    Dim currentX As Long, currentY As Long
    Dim deltaX As Long, deltaY As Long
    
    currentX = startX
    currentY = startY
    
    For i = 1 To numSteps
        deltaX = RandomLong(-maxStepSize, maxStepSize)
        deltaY = RandomLong(-maxStepSize, maxStepSize)
        currentX = currentX + deltaX
        currentY = currentY + deltaY
        SetCursorPos currentX, currentY
        Sleep RandomLong(10, 30)
    Next i
End Sub

' Smooth bezier-like curve movement
Private Sub MoveBezierCurve(startX As Long, startY As Long, endX As Long, endY As Long)
    Dim steps As Long
    Dim i As Long
    Dim t As Double
    Dim controlX As Long, controlY As Long
    Dim x As Long, y As Long
    
    ' Random control point for curve
    controlX = (startX + endX) / 2 + RandomLong(-50, 50)
    controlY = (startY + endY) / 2 + RandomLong(-50, 50)
    
    steps = RandomLong(15, 30)
    For i = 0 To steps
        t = i / steps
        ' Quadratic Bezier curve formula
        x = CLng((1 - t) * (1 - t) * startX + 2 * (1 - t) * t * controlX + t * t * endX)
        y = CLng((1 - t) * (1 - t) * startY + 2 * (1 - t) * t * controlY + t * t * endY)
        SetCursorPos x, y
        Sleep RandomLong(5, 15)
    Next i
End Sub

' Micro-jitter (small random movements around current position)
Private Sub MicroJitter(centerX As Long, centerY As Long, duration As Long)
    Dim startTime As Double
    startTime = Timer
    
    Do While (Timer - startTime) < (duration / 1000)
        SetCursorPos centerX + RandomLong(-3, 3), centerY + RandomLong(-3, 3)
        Sleep RandomLong(20, 50)
    Loop
End Sub

' ======================================
' MAIN ACTIVATION ROUTINE
' ======================================

' Perform randomized, human-like mouse activation sequence
Private Sub PerformActivation(x1 As Long, y1 As Long, timeRemaining As Range)
    Dim i As Long
    Dim iterations As Long
    Dim moveDistance As Long
    Dim pattern As Long
    Dim targetX As Long, targetY As Long
    
    ' Reset time remaining display
    timeRemaining.Interior.ColorIndex = xlNone
    timeRemaining.Font.Color = RGB(0, 0, 255)
    
    ' Randomize number of movement sequences
    iterations = RandomLong(MIN_ITERATIONS, MAX_ITERATIONS)
    
    ' Perform randomized movement patterns
    For i = 1 To iterations
        ' Random pause before movement (human-like hesitation)
        Sleep RandomLong(MIN_DELAY_MS, MAX_DELAY_MS)
        
        ' Choose random movement pattern
        pattern = RandomLong(1, 6)
        moveDistance = RandomLong(MIN_MOVE_DISTANCE, MAX_MOVE_DISTANCE)
        
        Select Case pattern
            Case 1  ' Circular movement
                MoveCircular x1, y1, moveDistance \ 2
            Case 2  ' Figure-8 pattern
                MoveFigureEight x1, y1, moveDistance \ 3
            Case 3  ' Random walk
                MoveRandomWalk x1, y1, RandomLong(5, 15), moveDistance \ 5
            Case 4  ' Bezier curve to random nearby point
                targetX = x1 + RandomLong(-moveDistance, moveDistance)
                targetY = y1 + RandomLong(-moveDistance, moveDistance)
                MoveBezierCurve x1, y1, targetX, targetY
            Case 5  ' Simple horizontal jiggle (original pattern but randomized)
                Call SimpleJiggle(x1, y1, moveDistance)
            Case 6  ' Micro-jitter
                MicroJitter x1, y1, RandomLong(100, 500)
        End Select
        
        ' Random chance of small pause
        If RandomBool(0.3) Then
            Sleep RandomLong(100, 300)
        End If
    Next i
    
    ' Return to approximate original position with smooth movement
    MoveBezierCurve x1 + RandomLong(-20, 20), y1 + RandomLong(-20, 20), x1, y1
    Sleep RandomLong(MIN_DELAY_MS, MAX_DELAY_MS)
    
    ' Randomized click pattern (sometimes no click, sometimes double-click)
    Dim clickPattern As Long
    clickPattern = RandomLong(1, 10)
    
    If clickPattern <= 7 Then
        ' 70% chance: Single click
        mouse_event MOUSEEVENTF_LEFTDOWN, 0&, 0&, 0&, 0&
        Sleep RandomLong(50, 150)
        mouse_event MOUSEEVENTF_LEFTUP, 0&, 0&, 0&, 0&
    ElseIf clickPattern <= 9 Then
        ' 20% chance: Double click
        mouse_event MOUSEEVENTF_LEFTDOWN, 0&, 0&, 0&, 0&
        Sleep RandomLong(40, 80)
        mouse_event MOUSEEVENTF_LEFTUP, 0&, 0&, 0&, 0&
        Sleep RandomLong(50, 100)
        mouse_event MOUSEEVENTF_LEFTDOWN, 0&, 0&, 0&, 0&
        Sleep RandomLong(40, 80)
        mouse_event MOUSEEVENTF_LEFTUP, 0&, 0&, 0&, 0&
    End If
    ' 10% chance: No click at all
    
    Sleep RandomLong(MIN_DELAY_MS, MAX_DELAY_MS)
    
    ' Randomized keyboard activity (various keys, not just NumLock)
    Dim keyPattern As Long
    keyPattern = RandomLong(1, 5)
    
    Select Case keyPattern
        Case 1  ' NumLock toggle
            SendKeys "{NUMLOCK}", True
            Sleep RandomLong(80, 150)
            SendKeys "{NUMLOCK}", True
        Case 2  ' ScrollLock toggle
            SendKeys "{SCROLLLOCK}", True
            Sleep RandomLong(80, 150)
            SendKeys "{SCROLLLOCK}", True
        Case 3  ' Shift key tap
            SendKeys "+", True
            Sleep RandomLong(80, 150)
        Case 4  ' Ctrl key tap (doesn't do anything by itself)
            SendKeys "^", True
            Sleep RandomLong(80, 150)
        Case 5  ' No keyboard activity
            ' Do nothing
    End Select
    
    Sleep RandomLong(MIN_DELAY_MS, MAX_DELAY_MS)
End Sub

' Simple horizontal jiggle (legacy pattern with randomization)
Private Sub SimpleJiggle(startX As Long, startY As Long, distance As Long)
    Dim j As Long
    Dim currentX As Long
    
    ' Move right with slight vertical randomness
    For j = 1 To distance
        currentX = startX + j
        SetCursorPos currentX, startY + RandomLong(-2, 2)
        If j Mod 5 = 0 Then Sleep RandomLong(1, 3)  ' Occasional micro-pause
    Next j
    
    ' Move left with slight vertical randomness
    For j = distance - 1 To 0 Step -1
        currentX = startX + j
        SetCursorPos currentX, startY + RandomLong(-2, 2)
        If j Mod 5 = 0 Then Sleep RandomLong(1, 3)
    Next j
End Sub
