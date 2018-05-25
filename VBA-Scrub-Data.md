Sub Monthly_Scrub()

Application.DisplayAlerts = False
Dim wb As Workbook: Set wb = ActiveWorkbook
Dim dateR As Date
dateR = wb.Worksheets("dates").Range("A11")

'--- Unhide sheets

Sheets("Mitek_Performance").Select
    Sheets("dates").Visible = True
    Sheets("dates").Select
    Sheets("Send_data").Visible = True
    Sheets("Send_data").Select
    Sheets("Rules_Performance_data").Visible = True
    Sheets("Rules_Performance_data").Select
    Sheets("OTP_Data_New").Visible = True
    Sheets("OTP_Data_New").Select
    Sheets("OTP_Data_Existing").Visible = True
    Sheets("OTP_Data_Existing").Select
    Sheets("mitek_data").Visible = True
    Sheets("mitek_data").Select


'--- Cleans send data


Sheets("Send_data").Select

Dim LR As Long
LR = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
Cells.AutoFilter Field:=2, Criteria1:="<=" & dateR
ALR = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
If ALR > 2 Then
    Range("A2:A" & LR).SpecialCells(xlCellTypeVisible).Select
    Range("A2:A" & LR).Delete
    Range("A1").Activate
End If
Cells.AutoFilter

'---- Cleans rules performance

Sheets("Rules_Performance_data").Select

Dim LR2 As Long
LR2 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
Cells.AutoFilter Field:=1, Criteria1:="<=" & dateR
ALR2 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
If ALR2 > 2 Then
    Range("A2:A" & LR2).SpecialCells(xlCellTypeVisible).Select
    Range("A2:A" & LR2).Delete
    Range("A1").Activate
End If
Cells.AutoFilter

'---- Cleans OTP Data New

Sheets("OTP_Data_New").Select

Dim LR3 As Long
LR3 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
Cells.AutoFilter Field:=1, Criteria1:="<=" & dateR
ALR3 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
If ALR3 > 2 Then
    Range("A51:A" & LR3).SpecialCells(xlCellTypeVisible).Select
    Range("A51:A" & LR3).Delete
    Range("A1").Activate
End If
Cells.AutoFilter

'---- Cleans OTP Data Existing

Sheets("OTP_Data_Existing").Select

Dim LR4 As Long
LR4 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
Cells.AutoFilter Field:=1, Criteria1:="<=" & dateR
ALR4 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
If ALR4 > 2 Then
    Range("A51:A" & LR4).SpecialCells(xlCellTypeVisible).Select
    Range("A51:A" & LR4).Delete
    Range("A1").Activate
End If
Cells.AutoFilter

'---- Cleans Mitek Data

Sheets("mitek_data").Select

Dim LR5 As Long
LR5 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
Cells.AutoFilter Field:=1, Criteria1:="<=" & dateR
ALR5 = ActiveSheet.Range("A" & Rows.Count).End(xlUp).Row
If ALR5 > 2 Then
    Range("A2:A" & LR5).SpecialCells(xlCellTypeVisible).Select
    Range("A2:A" & LR5).Delete
    Range("A1").Activate
End If
Cells.AutoFilter

   
    ActiveWorkbook.Save

End Sub



