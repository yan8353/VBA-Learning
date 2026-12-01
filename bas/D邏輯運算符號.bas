Attribute VB_Name = "D邏輯運算符號"
Option Explicit

'邏輯運算符號

' 與(And) 、 或(Or) 、 非(Not)

'於建構更複雜的條件表達式

Sub test4()
    Dim a%, b%, c%
    a = 3
    b = 5
    c = 9
    Debug.Print b > a And b < c
    Debug.Print a > b Or a < c
    Debug.Print Not a > b
    
    
End Sub
