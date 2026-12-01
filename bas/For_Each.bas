Attribute VB_Name = "For_Each"
Option Explicit

'For Each語法:

'   For Each 變數 In 陣列或集合
'
'   Next [變數]

'用於逐一巡覽陣列或集合中的每個元素。

Sub test1()
    Dim sht As Worksheet
    For Each sht In Worksheets
        Debug.Print sht.Name
        Next sht
        
End Sub

Sub test2()
    Dim cel As Range
    For Each cel In Range("a1:c7")
        If cel = 10 Then cel = ""
    Next
    
End Sub
