Sub Generate_Report()

Application.DisplayAlerts = False

Dim PWD As String
Dim UID As String
UID = "biq6"
PWD = "password1"
Dim wb As Workbook: Set wb = ActiveWorkbook

'-----------Unhide Sheets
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


'---------- Code brings in Mitek Perforamce
Dim SQL_String As String
Dim dbConnectStr As String
Set con = New ADODB.Connection
Set recset = New ADODB.Recordset
Dim recordCount As Long
dbConnectStr = "Provider = msdaora ; User Id = " & UID & " ; Password = " & PWD & " ; Data Source =" & "EMGP_RO;" ' ";"

Dim lRow As Long
Dim sht As Worksheet
Dim rng As Range

Set sht = wb.Worksheets("mitek_data")
Set dat = wb.Worksheets("dates")
Set rng = sht.Cells

lRow = sht.Range("A" & sht.Rows.Count).End(xlUp).Row

Dim querydate1 As String
Dim querydate2 As String

querydate1 = "'" & Format(wb.Sheets("dates").Range("L3"), "d-mmm-yy") & "'" 'Start date | Change range to change date cell location
querydate2 = "'" & Format(wb.Sheets("dates").Range("L4"), "d-mmm-yy") & "'" ' End date | Change range to change date cell location

con.ConnectionString = dbConnectStr

con.Open dbConnectStr 'ConnectionString

SQL_String = "select trunc(cid.create_date,'dd'), count(cid.cust_id), cid.ident_doc_upld_web_site_code, reas.bsns_desc reason_uploaded, ids.bsns_desc status_of_id, dtm.bsns_desc type_of_id, dtm.iso_cntry_code country_of_id from cust_ident_doc_upld_info cid left join ident_doc_stat ids " & _
"on ids.ident_doc_stat_code = cid.ident_doc_upld_stat_code left join ident_doc_upld_reas reas on reas.ident_doc_upld_reas_code = cid.ident_doc_upld_reas_code left join ident_doc_type_mgo dtm on dtm.ident_doc_type_code = cid.ident_doc_type_code " & _
"where trunc(cid.create_date) between " & querydate1 & " and " & querydate2 & " " & _
"group by trunc(cid.create_date,'dd'), cid.ident_doc_upld_web_site_code, reas.bsns_desc, ids.bsns_desc, dtm.bsns_desc, dtm.iso_cntry_code Order By trunc(cid.create_date,'dd')"

recset.Open SQL_String, con

rng.Parent.Cells(lRow + 1, 1).CopyFromRecordset recset ' pastes results from sql query
Do While Not recset.EOF = True
recset.MoveNext
Loop
recset.Close


'---------- Code brings in Send Volumes
Dim SQL_String1 As String
Dim dbConnectStr1 As String
Set con1 = New ADODB.Connection
Set recset1 = New ADODB.Recordset
Dim recordCount1 As Long
dbConnectStr1 = "Provider = msdaora ; User Id = " & UID & " ; Password = " & PWD & " ; Data Source =" & "EMGP_RO;" ' ";"

Dim LRow1 As Long
Dim sht1 As Worksheet
Dim rng1 As Range

Set sht1 = wb.Worksheets("Send_data")
Set dat1 = wb.Worksheets("dates")
Set rng1 = sht1.Cells

LRow1 = sht1.Range("A" & sht1.Rows.Count).End(xlUp).Row

Dim querydate3 As String
Dim querydate4 As String

querydate3 = "'" & Format(wb.Sheets("dates").Range("L8"), "d-mmm-yy") & "'" 'Start date | Change range to change date cell location
querydate4 = "'" & Format(wb.Sheets("dates").Range("L9"), "d-mmm-yy") & "'" ' End date | Change range to change date cell location

con1.ConnectionString = dbConnectStr1

con1.Open dbConnectStr1 'ConnectionString

SQL_String1 = "select count(et.emg_tran_id), trunc(et.create_date, 'DD'), et.tran_create_src_web_site_code from emg_transaction et where et.tran_stat_code = 'SEN' " & _
"and trunc(et.create_date) between " & querydate3 & " and " & querydate4 & " " & _
"group by " & _
"trunc(et.create_date, 'DD'), et.tran_create_src_web_site_code Order By trunc(et.create_date, 'DD')"

recset1.Open SQL_String1, con1

rng1.Parent.Cells(LRow1 + 1, 1).CopyFromRecordset recset1 ' pastes results from sql query
Do While Not recset1.EOF = True
recset1.MoveNext
Loop
recset1.Close



'---------- Code brings in Returning Customers
Dim SQL_String2 As String
Dim dbConnectStr2 As String
Set con2 = New ADODB.Connection
Set recset2 = New ADODB.Recordset
Dim recordCount2 As Long
dbConnectStr2 = "Provider = msdaora ; User Id = " & UID & " ; Password = " & PWD & " ; Data Source =" & "EMGP_RO;" ' ";"

Dim LRow2 As Long
Dim sht2 As Worksheet
Dim rng2 As Range

Set sht2 = wb.Worksheets("OTP_Data_Existing")
Set dat2 = wb.Worksheets("dates")
Set rng2 = sht2.Cells

LRow2 = sht2.Range("A" & sht2.Rows.Count).End(xlUp).Row

Dim querydate7 As String
Dim querydate8 As String

querydate7 = "'" & Format(wb.Sheets("dates").Range("L18"), "d-mmm-yy") & "'" 'Start date | Change range to change date cell location
querydate8 = "'" & Format(wb.Sheets("dates").Range("L19"), "d-mmm-yy") & "'" ' End date | Change range to change date cell location

con2.ConnectionString = dbConnectStr2

con2.Open dbConnectStr2 'ConnectionString

SQL_String2 = "Select trunc(tn.create_date, 'dd') as ""Month"", tn.tran_create_src_web_site_code, GST_TRAN_FLAG, case when SYS_AUTO_RSLT_CODE IN ('APRV', 'REJ') then 'System' when SYS_AUTO_RSLT_CODE in ('CHLG') then '2FA' else 'Review' end as ""ReviewType"", case when (ta.tran_reas_code in ('1', '2')) then 'Approve' when (ta.tran_reas_code in ('3', '4')) then 'Deny' when (ta.tran_reas_code in ('219'))then 'Otp' else 'OCR Pending' end as ""OverallDecision"", ta2.tran_reas_code as ""Pended"", count(tn.emg_tran_id) as ""Count"" " & _
"from emg_transaction tn, emg_tran_action ta, emg_tran_action ta2, emg_tran_score  ts " & _
"where trunc(tn.create_date) between to_date(" & querydate7 & ") and to_date(" & querydate8 & ") " & _
"and tn.emg_tran_id = ta.emg_tran_id and tn.emg_tran_id = ts.emg_tran_id and ta.emg_tran_actn_id = (select tran_act_id from (select ta1.emg_tran_actn_id tran_act_id, ta1.emg_tran_id, ta1.create_date, row_number() over (partition by ta1.emg_tran_id order by ta1.create_date desc) r " & _
"from emg_tran_action ta1 where ta1.emg_tran_id = tn.emg_tran_id and ta1.tran_reas_code in ('1', '2', '3', '4','219','226','227')) where r =1) and tn.emg_tran_id = ta2.emg_tran_id(+) and ta2.tran_reas_code(+) in (5) " & _
"and exists (select 'X' from emg_transaction et where et.snd_cust_id = tn.snd_cust_id and trunc(et.create_date, 'DD') < trunc(tn.create_date, 'DD') and et.lgcy_ref_nbr is not null) " & _
"group by trunc(tn.create_date, 'dd'), tn.tran_create_src_web_site_code, GST_TRAN_FLAG, CASE when SYS_AUTO_RSLT_CODE IN ('APRV', 'REJ') then 'System' when SYS_AUTO_RSLT_CODE in ('CHLG') then '2FA' else 'Review' end, case when (ta.tran_reas_code in ('1', '2')) then 'Approve' when (ta.tran_reas_code in ('3', '4')) then 'Deny' when (ta.tran_reas_code in ('219'))then 'Otp' else 'OCR Pending' end, ta2.tran_reas_code Order By trunc(tn.create_date, 'dd')"

recset2.Open SQL_String2, con2

rng2.Parent.Cells(LRow2 + 1, 1).CopyFromRecordset recset2 ' pastes results from sql query
Do While Not recset2.EOF = True
recset2.MoveNext
Loop
recset2.Close


'---------- Code brings in New Customers
Dim SQL_String3 As String
Dim dbConnectStr3 As String
Set con3 = New ADODB.Connection
Set recset3 = New ADODB.Recordset
Dim recordCount3 As Long
dbConnectStr3 = "Provider = msdaora ; User Id = " & UID & " ; Password = " & PWD & " ; Data Source =" & "EMGP_RO;" ' ";"

Dim LRow3 As Long
Dim sht3 As Worksheet
Dim rng3 As Range

Set sht3 = wb.Worksheets("OTP_Data_New")
Set dat3 = wb.Worksheets("dates")
Set rng3 = sht3.Cells

LRow3 = sht3.Range("A" & sht3.Rows.Count).End(xlUp).Row

Dim querydate5 As String
Dim querydate6 As String

querydate5 = "'" & Format(wb.Sheets("dates").Range("L13"), "d-mmm-yy") & "'" 'Start date | Change range to change date cell location
querydate6 = "'" & Format(wb.Sheets("dates").Range("L14"), "d-mmm-yy") & "'" ' End date | Change range to change date cell location

con3.ConnectionString = dbConnectStr3

con3.Open dbConnectStr3 'ConnectionString

SQL_String3 = "select Mth, GST_TRAN_FLAG, case when SYS_AUTO_RSLT_CODE IN ('APRV', 'REJ') then 'System' when SYS_AUTO_RSLT_CODE in ('CHLG') then '2FA' else 'Review' end as ""ReviewType"", case when (reas in ('1', '2')) then 'Approve' when (reas in ('3', '4')) then 'Deny' when (reas in ('219'))then 'Otp' else 'OCR Pending' end as ""OverallDecision"", TRAN_CREATE_SRC_WEB_SITE_CODE, tran_reas as ""Pended"", count(snd_cust_id) as ""Count"" " & _
"from (select * from (select trunc(tn.create_date, 'dd') as Mth, tn.tran_rvw_prcs_code, tn.snd_cust_id, tn.emg_tran_id, ta.tran_reas_code reas, TS.SYS_AUTO_RSLT_CODE, TN.EMG_TRAN_TYPE_CODE, TN.LGCY_REF_NBR, TN.TRAN_CREATE_SRC_WEB_SITE_CODE, TN.GST_TRAN_FLAG, ta2.tran_reas_code as tran_reas, ROW_NUMBER() OVER(PARTITION BY tn.snd_cust_id ORDER BY tn.create_date asc) RNum  " & _
"from emg_transaction tn, emg_tran_action ta, emg_tran_action ta2, EMG_TRAN_SCORE  TS where tn.snd_cust_id in (SELECT CUST_ID FROM CUSTOMER " & _
"WHERE CREATE_DATE >= " & _
"TO_DATE(" & querydate5 & ") " & _
"AND TRUNC(CREATE_DATE) <= " & _
"TO_DATE(" & querydate6 & ")) " & _
"and trunc(tn.create_date, 'dd') between " & _
"to_date(" & querydate5 & ") and to_date(" & querydate6 & ") " & _
"and tn.emg_tran_id = ta.emg_tran_id AND TN.EMG_TRAN_ID = TS.EMG_TRAN_ID and ta.emg_tran_actn_id = (select tran_act_id from (select ta1.emg_tran_actn_id tran_act_id, ta1.emg_tran_id, ta1.create_date, row_number() over (partition by ta1.emg_tran_id order by ta1.create_date desc) r " & _
"from emg_tran_action ta1 " & _
"where ta1.emg_tran_id = tn.emg_tran_id and ta1.tran_reas_code in ('1', '2', '3', '4','219','226','227')) where r =1) and tn.emg_tran_id = ta2.emg_tran_id(+) and ta2.tran_reas_code(+) in (5)) where RNum = 1) " & _
"group by Mth, GST_TRAN_FLAG, CASE when SYS_AUTO_RSLT_CODE IN ('APRV', 'REJ') then 'System' when SYS_AUTO_RSLT_CODE in ('CHLG') then '2FA' else 'Review' end, case when (reas in ('1', '2')) then 'Approve' when (reas in ('3', '4')) then 'Deny' when (reas in ('219'))then 'Otp' else 'OCR Pending' end, TRAN_CREATE_SRC_WEB_SITE_CODE, tran_reas Order By Mth"

recset3.Open SQL_String3, con3

rng3.Parent.Cells(LRow3 + 1, 1).CopyFromRecordset recset3 ' pastes results from sql query
Do While Not recset3.EOF = True
recset3.MoveNext
Loop
recset3.Close

'---------- Code brings in Actimze Rules
Dim SQL_String4 As String
Dim dbConnectStr4 As String
Set con4 = New ADODB.Connection
Set recset4 = New ADODB.Recordset
Dim recordCount4 As Long
dbConnectStr4 = "Provider = msdaora ; User Id = " & UID & " ; Password = " & PWD & " ; Data Source =" & "ACTP_RO;" ' ";"

Dim LRow4 As Long
Dim sht4 As Worksheet
Dim rng4 As Range

Set sht4 = wb.Worksheets("Rules_Performance_data")
Set dat4 = wb.Worksheets("dates")
Set rng4 = sht4.Cells

LRow4 = sht4.Range("A" & sht4.Rows.Count).End(xlUp).Row

Dim querydate9 As String
Dim querydate10 As String

querydate9 = "'" & Format(wb.Sheets("dates").Range("L24"), "d-mmm-yy") & "'" 'Start date | Change range to change date cell location
querydate10 = "'" & Format(wb.Sheets("dates").Range("L25"), "d-mmm-yy") & "'" ' End date | Change range to change date cell location

con4.ConnectionString = dbConnectStr4

con4.Open dbConnectStr4 'ConnectionString

SQL_String4 = "SELECT trunc(ff.trx_normalized_datetime,'dd') day, r.name RULE_NAME, count(distinct ff.transaction_key) FROM IDBIFM_DATA.rcm_rules r, IDBIFM_DATA.ard_result_policy_rule pr, IDBIFM_DATA.ff_all_transactions ff WHERE r.rule_id = pr.rule_id AND pr.result_id = ff.actimize_transaction_key " & _
"AND trunc(ff.trx_normalized_datetime)  between to_date(" & querydate9 & ") and to_date(" & querydate10 & ") " & _
"group by trunc(ff.trx_normalized_datetime,'dd') , r.name Order By trunc(ff.trx_normalized_datetime,'dd')"

recset4.Open SQL_String4, con4

rng4.Parent.Cells(LRow4 + 1, 1).CopyFromRecordset recset4 ' pastes results from sql query
Do While Not recset4.EOF = True
recset4.MoveNext
Loop
recset4.Close

'--------------Refresh All
ActiveWorkbook.RefreshAll

'---------------Format Rules Performance

Sheets("Rules_Performance").Select
    Cells.Select
    Selection.ClearContents
    Range("A1").Select
    Sheets("Rules_Performance_data").Select
    ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:= _
        "Rules_Performance_data!R1C1:R100000C3", Version:=6).CreatePivotTable _
        TableDestination:="Rules_Performance!R1C1", TableName:="PivotTable2", _
        DefaultVersion:=6
    Sheets("Rules_Performance").Select
    Cells(1, 1).Select
    With ActiveSheet.PivotTables("PivotTable2")
        .ColumnGrand = True
        .HasAutoFormat = True
        .DisplayErrorString = False
        .DisplayNullString = True
        .EnableDrilldown = True
        .ErrorString = ""
        .MergeLabels = False
        .NullString = ""
        .PageFieldOrder = 2
        .PageFieldWrapCount = 0
        .PreserveFormatting = True
        .RowGrand = True
        .SaveData = True
        .PrintTitles = False
        .RepeatItemsOnEachPrintedPage = True
        .TotalsAnnotation = False
        .CompactRowIndent = 1
        .InGridDropZones = False
        .DisplayFieldCaptions = True
        .DisplayMemberPropertyTooltips = False
        .DisplayContextTooltips = True
        .ShowDrillIndicators = True
        .PrintDrillIndicators = False
        .AllowMultipleFilters = False
        .SortUsingCustomLists = True
        .FieldListSortAscending = False
        .ShowValuesRow = False
        .CalculatedMembersInFilters = False
        .RowAxisLayout xlCompactRow
    End With
    With ActiveSheet.PivotTables("PivotTable2").PivotCache
        .RefreshOnFileOpen = False
        .MissingItemsLimit = xlMissingItemsDefault
    End With
    ActiveSheet.PivotTables("PivotTable2").RepeatAllLabels xlRepeatLabels
    With ActiveSheet.PivotTables("PivotTable2").PivotFields("DAY")
        .Orientation = xlColumnField
        .Position = 1
    End With
    With ActiveSheet.PivotTables("PivotTable2").PivotFields("RULE_NAME")
        .Orientation = xlRowField
        .Position = 1
    End With
    ActiveSheet.PivotTables("PivotTable2").AddDataField ActiveSheet.PivotTables( _
        "PivotTable2").PivotFields("COUNT(DISTINCTFF.TRANSACTION_K"), _
        "Count of COUNT(DISTINCTFF.TRANSACTION_K", xlCount
    With ActiveSheet.PivotTables("PivotTable2").PivotFields( _
        "Count of COUNT(DISTINCTFF.TRANSACTION_K")
        .Caption = "Sum of COUNT(DISTINCTFF.TRANSACTION_K"
        .Function = xlSum
    End With
       ActiveSheet.PivotTables("PivotTable2").PivotFields("DAY").AutoSort xlDescending _
        , "DAY"
      With ActiveSheet.PivotTables("PivotTable2").PivotFields("DAY")
        .PivotItems("(blank)").Visible = False
    End With
    Range("B3").Select
    ActiveSheet.PivotTables("PivotTable2").PivotFields("RULE_NAME").AutoSort _
        xlDescending, "Sum of COUNT(DISTINCTFF.TRANSACTION_K", ActiveSheet.PivotTables( _
        "PivotTable2").PivotColumnAxis.PivotLines(1), 1
    ActiveWindow.ScrollColumn = 1
    Columns("A:A").Select
    Selection.ColumnWidth = 100
    Range("A1").Select
 

'-----------Save
Sheets("Graphs").Select
ActiveWorkbook.Save

'-----------Hide and Delete Sheets

    Sheets("dates").Select
    ActiveWindow.SelectedSheets.Visible = False
    Sheets("Send_data").Select
    ActiveWindow.SelectedSheets.Delete
    Sheets("Rules_Performance_data").Select
    ActiveWindow.SelectedSheets.Delete
    Sheets("OTP_Data_New").Select
    ActiveWindow.SelectedSheets.Delete
    Sheets("OTP_Data_Existing").Select
    ActiveWindow.SelectedSheets.Delete
    Sheets("mitek_data").Select
    ActiveWindow.SelectedSheets.Delete
    Sheets("Graphs").Select

'-----------Save As
    ActiveWorkbook.SaveAs "\\ad\dpt\ElectronicOperations\Digital_Analytics\Automated_Reports\MGO_Performance_Report", xlOpenXMLWorkbook
    

End Sub


Sub Unhide_Sheets()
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

End Sub

Sub Hide_Sheets()
Sheets(Array("dates", "Send_data", "Rules_Performance_data", "OTP_Data_New", _
        "OTP_Data_Existing", "mitek_data")).Select
    Sheets("mitek_data").Activate
    ActiveWindow.SelectedSheets.Visible = False
    Sheets("MGOUS").Select
    
End Sub


Sub FormatPivot()

Sheets("Rules_Performance").Select

Dim pt As PivotTable
Dim pf As PivotField
Dim pi As PivotItem

Set pt = ActiveSheet.PivotTables("PivotTable42")
Set pf = pt.PivotFields("DAY")

For Each pi In pf.PivotItems
    pi.Visible = True
    Next pi
    
    Range("C5").Select
    ActiveSheet.PivotTables("PivotTable42").PivotFields("RULE_NAME").AutoSort _
        xlDescending, "Sum of COUNT(DISTINCTFF.TRANSACTION_K", ActiveSheet.PivotTables( _
        "PivotTable42").PivotColumnAxis.PivotLines(2), 1
        ActiveSheet.PivotTables("PivotTable42").PivotFields("DAY").PivotItems("(blank)").Visible = False
    
    Columns("A:A").Select
    Selection.ColumnWidth = 100
    Range("A1").Select
    Sheets("MGOUS").Select
End Sub
