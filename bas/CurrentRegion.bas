Attribute VB_Name = "CurrentRegion"
Option Explicit

'2、CurrentRegion  實際操作為 Ctrl+a

'它是單元格的一個屬性。
'意思是【單元格所在的區域】。
'這個區域是和單元格【連續的區域】行和列都算。


Sub test2()
    Range("D3").CurrentRegion.Select
    
End Sub
