VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

' ======================================
' Workbook Event Handlers
' ======================================
' This code goes in the ThisWorkbook module

Private Sub Workbook_Open()
    ' Display welcome message
    MsgBox "Mouse Jiggler Ready!" & vbCrLf & vbCrLf & _
           "Click 'Start Monitoring' button to begin." & vbCrLf & _
           "Set your activation time in cell B7." & vbCrLf & vbCrLf & _
           "The script will keep your computer active automatically.", _
           vbInformation, "Mouse Jiggler"
    
    ' Activate Sheet1
    Worksheets("Sheet1").Activate
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Warn user if closing while running
    Dim response As VbMsgBoxResult
    response = MsgBox("Are you sure you want to close?" & vbCrLf & _
                      "The mouse jiggler will stop running.", _
                      vbQuestion + vbYesNo, "Mouse Jiggler")
    
    If response = vbNo Then
        Cancel = True
    End If
End Sub

