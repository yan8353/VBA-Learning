Attribute VB_Name = "End_虫じ妮┦"
Option Explicit

'3 End 虫じ妮┦ㄣΤ把计

'粂猭: 膀非虫じ.End(把计)

'把计      虏糶


'xlToLegt  1
'xlToRight 2
'xlUp      3
'xlDown    4

Sub test3()
    Range("a65536").End(xlUp).Select
End Sub

Sub test4()
   'Debug.Print Cells.Rows.Count
   'Range("a" & Cells.Rows.Count).End(xlUp).row
   Debug.Print Cells(1, Cells.Columns.Count).End(1).Column
End Sub

Sub test5()
    Dim rowMax As Long
    Dim colmax As Long
    rowMax = Range("a" & Cells.Rows.Count).End(xlUp).Row
    colmax = Cells(1, Cells.Columns.Count).End(1).Column
    
    'Range("a1", Cells(rowMax, colmax)).Select
    Range("a1").Resize(rowMax, colmax).Select
    
End Sub
'excel矪縵匡家Αㄏノ
Sub test6()
     Dim rowMax As Long
     If Sheet3.AutoFilterMode = True Then
        Sheet3.AutoFilter.ShowAllData
     End If
     rowMax = Range("a" & Cells.Rows.Count).End(xlUp).Row
     
     Debug.Print rowMax
End Sub
