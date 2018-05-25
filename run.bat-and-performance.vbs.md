Create run.bat and then point it to .vbs file. Point .vbs file to excel macro file.
-----------
cscript MGO_Performance_Report.vbs "C:\Users\biq6\My Documents\Automated_Reports\MGO_Performance_Report\MGO_Performance_Report.xlsm"
-----------
Option Explicit

Dim xlApp, xlBook

Set xlApp = CreateObject("Excel.Application")
xlApp.DisplayAlerts = False
xlApp.Visible = False

Set xlBook = xlApp.Workbooks.Open("C:\Users\biq6\Documents\Automated_Reports\MGO_Performance_Report\MGO_Performance_Report.xlsm", 0, False)

xlApp.Run "Generate_Report"

xlBook.Save
xlBook.Close


set xlBook = Nothing 
set xlApp = Nothing

WScript.Echo "Finished."

xlApp.Quit
WScript.Quit
------------