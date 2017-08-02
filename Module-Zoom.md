The Module Zoom sub MyZoomAssignKeys should be invoked from the PERSONAL.XLSB
Add the following code to ThisWorkbook

`Private Sub Workbook_Open()`  
`    MyZoomAssignKeys`  
`    Application.StatusBar = False`  
`End Sub`  

`Private Sub Workbook_Open()  
    MyZoomAssignKeys  
    Application.StatusBar = False  
End Sub`

