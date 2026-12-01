Attribute VB_Name = "UserdRange"
Option Explicit


'1、 UserdRange

' 它是一個工作表的一個屬性。
' 意思是工作表中【已經使用的區域】，
' 可以叫做【編輯過的區域】。
' 能表示出excel表格裡已修改但不可視的部分

Sub test1()
    Sheet1.UsedRange.Select
End Sub


