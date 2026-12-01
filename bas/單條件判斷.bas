Attribute VB_Name = "單條件判斷"
Option Explicit

'單條件判斷

'語法:

'  IF 條件 Then
'     成立執行 ------> If條件 Then 成立執行
'  End If

Sub test1()
'    If Range("a1") > 0 Then
'        Range("b1") = "大於0 "
'
'    End If
    If Range("a1") > 0 Then Range("b1") = "大於0 "
            
End Sub

'   If 條件 Then
'       成立執行 -------> If 條件 Then 成立
'   Else
'       不成立執行
'   Emd If

Sub test2()
'    If Range("a1") > 0 Then
'        Range("b1") = "大於0"
'    Else
'        Range("b1") = "小於或等於0"
'    End If
    
    If Range("a1") > 0 Then Range("b1") = "大於0" Else Range("b1") = "小於或等於0"
  
    
End Sub
