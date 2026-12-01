Attribute VB_Name = "嵌套"
Option Explicit

'嵌套語法

Sub test4()
    Select Case [a2]
        Case "國文"
            If [b2] <= 80 Then [c2] = "良好"
    End Select
End Sub

