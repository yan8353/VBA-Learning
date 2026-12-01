Attribute VB_Name = "多條件判斷"
Option Explicit

'多條件判斷

'語法:

'   If 條件1 and 條件2 then
'       成立執行   -----------> If 條件 and 條件2 then 成立執行
'   End If

Sub test3()
'    If Range("a1") >= 60 And Range("b1") <= 80 Then
'        Range("c1") = "合格"
        
     If Range("a1") >= 60 And Range("b1") <= 80 Then Range("c1") = "合格"

End Sub



'   If 條件1 Then
'       條件1成立執行
'   ElseIf 條件2 Then
'       條件2成立執行
'   Else
'       其他情況，執行
'   End If

Sub test4()
    If Range("b1") < 60 Then
        Range("c1") = "二次加工"
    ElseIf Range("b1") > 80 Then
        Range("c1") = "報廢"
    Else
        Range("c1") = "合格"
    End If
End Sub
