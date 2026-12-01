Attribute VB_Name = "Exit_For"
Option Explicit

'Exit_For 可以跳出當前的For循環
'鍵盤F8可逐步觀察程式運行
Sub test6()
    Dim i As Long
    For i = 1 To Worksheets.Count
        Debug.Print Worksheets(i).Name
        If Worksheets(i).Name = "工作表2" Then Exit For
    Next i
        
End Sub
