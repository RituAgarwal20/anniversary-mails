Set MyApp=CreateObject("Excel.Application")
MyApp.DisplayAlerts=False
MyApp.AlertBeforeOverwriting = False
Set MyWorkbook = MyApp.Workbooks.Open("C:\Users\ritu.agarwal\Desktop\anna\anniversary.xlsm")
MyWorkbook.Close(False)
MyApp.Quit

Set MyWorkbook = Nothing
Set MyApp = Nothing 

