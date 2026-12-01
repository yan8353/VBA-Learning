Attribute VB_Name = "內容判斷"
Option Explicit

'內容判斷
'多個內容用逗號隔開，相當於or

Sub test3()
    Select Case [a2]
        Case "1月", "2月", "3月"
            [b2] = "第1季度"
            
        Case "4月", "5月", "6月"
            [b2] = "第2季度"
        
        Case "7月", "8月", "9月"
            [b2] = "第3季度"
        
        Case "10月", "11月", "12月"
            [b2] = "第4季度"
    End Select
    
End Sub

