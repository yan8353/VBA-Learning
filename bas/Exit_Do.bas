Attribute VB_Name = "Exit_Do"
Option Explicit

'Exit_Do 可以跳出當前的Do循環

Sub test2()
    Dim k As Long
    k = 1
    Do
        If k >= 5 Then Exit Do
        Debug.Print k
        k = k + 1
        
    Loop
    
End Sub
