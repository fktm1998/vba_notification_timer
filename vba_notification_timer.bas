Attribute VB_Name = "Module1"
Option Explicit

'WindowsAPI
Declare PtrSafe Function MessageBox Lib "User32.dll" Alias "MessageBoxA" (ByVal hWnd As Long, ByVal lpText As String, ByVal lpCaption As String, ByVal uType As Long) As Long
Const MB_OK As Long = &H0
Const MB_TOPMOST As Long = &H40000

'User Settings
Const TIME_TASK1 As String = "10:01:00"
Const MESSAGE_TASK1 As String = "サンプル通知1"
Const TIME_TASK2 As String = "10:02:00"
Const MESSAGE_TASK2 As String = "サンプル通知2"

Sub StartTask1Timer()
    Application.OnTime TimeValue(TIME_TASK1), "Task1", , True
End Sub
Sub StopTask1Timer()
    Application.OnTime TimeValue(TIME_TASK1), "Task1", , False
End Sub

Sub StartTask2Timer()
    Application.OnTime TimeValue(TIME_TASK2), "Task2", , True
End Sub
Sub StopTask2Timer()
    Application.OnTime TimeValue(TIME_TASK2), "Task2", , False
End Sub


Sub Task1()
    ShowTopMostMessage MESSAGE_TASK1
End Sub
Sub Task2()
    ShowTopMostMessage MESSAGE_TASK2
End Sub


Sub ShowTopMostMessage(ByVal lpText As String)
    Const lpCaption As String = "Notification"
    MessageBox 0, lpText, lpCaption, MB_OK Or MB_TOPMOST
End Sub


'References
'https://www.youtube.com/watch?v=ghEMTwkwusI
'https://tech.chasou.com/vba/vba1_32/
