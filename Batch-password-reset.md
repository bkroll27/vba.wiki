Option Explicit

Sub ChangeAllPasswords()
Dim strPath As String
Dim strFile As String
Dim wkb As Workbook
Dim wks As Worksheet

strPath = "C:\" 'Update Network path

On Error GoTo ErrHandler
Application.ScreenUpdating = False

strFile = Dir(strPath & "\*.xls")
Do While strFile <> ""
Set wkb = Workbooks.Open _
(Filename:=strPath & "\" & strFile, UpdateLinks:=0, Password:="OldPassword") 'Update this. Remove UpdateLinks:=0 if it errors out.

For Each wks In wkb.Worksheets
With wks
On Error GoTo ErrHandler

ActiveWorkbook.Password = "NewPassword" 'Update this
ActiveWorkbook.Save

End With
Next
wkb.Close (True)
strFile = Dir
Loop

MsgBox "Done"

ExitHandler:
Set wks = Nothing
Set wkb = Nothing
Application.ScreenUpdating = True
Exit Sub

ErrHandler:
MsgBox Err.Description, vbExclamation
Resume ExitHandler
End Sub
