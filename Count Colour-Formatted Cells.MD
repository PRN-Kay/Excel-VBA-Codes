# Count Colour-Formatted Cells

Function CountColor(rng As Range, color As Range) As Long
    Dim cell As Range
    Dim count As Long
    Application.Volatile
    For Each cell In rng
        If cell.Interior.Color = color.Interior.Color Then
            count = count + 1
        End If
    Next cell
    CountColor = count
End Function
 
 
 
 
 
## How to use:
Press Alt + F11 to open the VBA editor.
 
Insert a new module.
 
Paste the code.
 
 

# In Excel, use it like:
 
=CountColor(A1:A100, C1)

