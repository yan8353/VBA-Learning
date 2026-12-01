Attribute VB_Name = "定義變數"
' 三、 為什麼要定義變數

'1、 VBA示弱類型語言，不定義變數也可以用。

Sub test1()
    abc = "hello world"
    MsgBox abc
End Sub

'2、 定義變數可以加快程式執行效率，程式更具有可讀性，易於理解。

'3、 更容易發現錯誤，易於維護。

Sub test2()
    Dim a, b, Sum
    a = 10
    b = 20
    Sum = a + b
    MsgBox Sum
    
End Sub


'  擴展:變數命名法
'   1、駝峰命名法
'   2、帕斯卡命名法
'   3、下滑線命名法
'   4、匈牙利命名法

