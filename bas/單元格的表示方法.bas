Attribute VB_Name = "單元格的表示方法"
Option Explicit

' 一、 單個單元格的表示方法

Sub test1()
    'Range("b5").Select
    'Cells(5, 2).Select
    'Cells(5, "b").Select
    [b5].Select
    
End Sub

'二、 多個單元格的表示方式

'1 、連續區域

Sub test2()
    'Range("A1:B5").Select
    'Range("a1", "b5").Select
    'Range(Range("a1"), Range("b5")).Select
    [a1:b5].Select
End Sub

'2 、不連續區域 ，並集

Sub test3()
    'Range("a1, b5,b8:b11").Select
    'Range("a1: b5,b4:c8").Select
    [a1: b5,b8:b11].Select
End Sub

'3. 多個區域的交集

Sub test4()
    Range("a1: b5 ,b4:c8").Select
End Sub

