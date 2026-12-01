Attribute VB_Name = "工作表選定"
Option Explicit

'1、 Acticesheet
'表示的當前選中(激活)的工作表。

Sub test()

    Debug.Print Acticesheet.Name
    
End Sub

'2、 worksheets("名稱")
'當我們知道工作表名稱的時候
'常用這個方法來表示

Sub test2()

    Worksheets("AAA").Select
    
End Sub

'3、 codename 代碼名稱

Sub test3()
    ABC.Select
End Sub
'4、 序號，從左到右的排列順序
Sub test4()
    Sheets(3).Select
End Sub
