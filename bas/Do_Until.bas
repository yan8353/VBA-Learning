Attribute VB_Name = "Do_Until"
Option Explicit

'Do_Until 語法:

' 前置表達式                後置表達式

' Do Until 條件表達式       Do

'       ...     →    ...
'
' Loop                      Loop Until 條件表達式

' 表達式為【false】，執行循環；為【true】跳出循環。

Sub test3()
    Dim k As Long
    k = 1
    Do Until k >= 5
        Debug.Print k
        k = k + 1
        
    Loop
    
End Sub
