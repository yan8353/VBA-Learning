Attribute VB_Name = "嵌套IF語句"
Option Explicit

'嵌套If語句

'   If 條件1 Then
'       If 條件2 Then
'           條件2成立執行
'       Else
'           其他情況，執行
'       End If
'   End If

Sub test5()
    If Range("a1") = "國文" Then
        If Range("b1") >= 60 And Range("b1") <= 80 Then
                Range("c1") = "良好"
        End If
    End If
End Sub
    
