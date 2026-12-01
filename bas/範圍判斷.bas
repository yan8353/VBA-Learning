Attribute VB_Name = "範圍判斷"
Option Explicit

'語法:

'      Select Case 要判斷的內容
'           Case 條件1
'               滿足條件1時執行
'           Case 條件2
'               滿足條件2時執行
'           ...
'           Case Else
'               都不滿足時執行
'       End Select

'範圍判斷

'判斷 >< = <> >= <=
'使用Is關鍵字

Sub test1()
    Select Case [a2]
        Case Is >= 60
            [b2] = "合格"
        Case Else
            [b2] = "不合格"
    End Select

End Sub

'判斷區間
'使用To關鍵字,包含邊界


Sub test2()
    Select Case [a2]
        Case Is < 60
            [b2] = "較差"
        Case 60 To 80
            [b2] = "良好"
        Case Is > 80
            [b2] = "優秀"
    End Select
    
End Sub
