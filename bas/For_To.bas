Attribute VB_Name = "For_To"
Option Explicit

'   For To語法:

'   For 變數 = 起始值 To 結束值 Step 遞增 / 遞減值
'
'   Next [變數]

'遞增:每次增加的數字，可省略，默認step1
'用於指定一個循環變數，在指定的範圍內逐步遞增或遞減執行
'遞增: step 正數
'遞減: step負數


'從頭列印工作表
Sub test3()
    Dim i As Long
    For i = 1 To Worksheets.Count 'Step 1
        Debug.Print Worksheets(i).Name
    Next i
End Sub
'從尾列印工作表
Sub test4()
    Dim i As Long
    For i = Worksheets.Count To 1 Step -1
        Debug.Print Worksheets(i).Name
    Next i
End Sub

'清空數值為10的欄位

Sub test5()
    Dim i, j
    For i = 1 To 7
        For j = 1 To 3
            If Cells(i, j) = 10 Then Cells(i, j) = ""
        Next
    Next
End Sub
