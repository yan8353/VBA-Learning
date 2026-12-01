Attribute VB_Name = "A算數運算符號"
Option Explicit

'算數運算符號

' + 加
' - 減
' * 乘
' / 除
' ^ 冪
' \ 整除
' Mod 求餘

Sub test1()
    Dim a%, b%
    a = 3
    b = 5
    Debug.Print (a + b) * a
    Debug.Print b ^ a
    Debug.Print b \ a
    Debug.Print b Mod a
    
End Sub
