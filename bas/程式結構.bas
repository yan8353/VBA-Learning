Attribute VB_Name = "程式結構"

Sub 第一個程式()
    MsgBox "這是第一個程式"
End Sub

Rem 這是第二個程式，示範程式結構
Sub 第二個程式()
    Dim str As String '定義變數
    ste = "這是第二個程式" '變數賦值
    MsgBox ste '輸出結果
    
End Sub

Function mysum(n)

    Dim i
    For i = 1 To n
        mysum = mysum + i
    Next
    
End Function

