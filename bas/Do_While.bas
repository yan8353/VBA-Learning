Attribute VB_Name = "Do_While"
Option Explicit

'Do While 語法:

'   前置表達式

'   Do While 條件表達式

'       ...
'
'   Loop

'   先判讀表達式為【true】，執行循環；為【false】跳出循環。

Sub test1()
    Dim k As Long
    k = 1
    Do While k < 5
        Debug.Print k
        k = k + 1
        
    Loop
    
End Sub


'   後置表達式

'   Do
'       ...
'
'   Loop While 條件表達式

'   先執行程式，在判斷表達式為【true】，執行循環；為【false】跳出循環。

Sub test2()
    Dim k As Long
    k = 6
    Do
        Debug.Print k
        k = k + 1
        
    Loop While k < 5
    
End Sub

