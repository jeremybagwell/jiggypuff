VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

' ======================================
' Sheet1 Event Handlers and Controls
' ======================================
' This code goes in the Sheet1 module

Private isRunning As Boolean

Private Sub Worksheet_Activate()
    ' Initialize buttons if they don't exist
    Call CreateControlButtons
End Sub

' Create Start/Stop buttons
Private Sub CreateControlButtons()
    Dim startBtn As Button
    Dim stopBtn As Button
    Dim btnExists As Boolean
    
    On Error Resume Next
    ' Check if buttons already exist
    btnExists = Not (Me.Buttons("btnStart") Is Nothing)
    On Error GoTo 0
    
    If btnExists Then Exit Sub
    
    ' Create Start button
    Set startBtn = Me.Buttons.Add(530, 10, 100, 30)
    With startBtn
        .Name = "btnStart"
        .Caption = "Start Monitoring"
        .OnAction = "StartMonitoring"
    End With
    
    ' Create Stop button
    Set stopBtn = Me.Buttons.Add(530, 50, 100, 30)
    With stopBtn
        .Name = "btnStop"
        .Caption = "Stop Monitoring"
        .OnAction = "StopMonitoring"
    End With
End Sub

' Start button handler
Sub StartMonitoring()
    If isRunning Then
        MsgBox "Already running!", vbInformation
        Exit Sub
    End If
    
    isRunning = True
    Application.Run "MouseMove"
End Sub

' Stop button handler (Note: will stop on next loop iteration)
Sub StopMonitoring()
    isRunning = False
    MsgBox "Monitoring will stop after current cycle.", vbInformation
End Sub

