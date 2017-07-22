### OBJECTIVE

VBA Scripts to automate managing burn downs and CR/WR statuses via NeoCQ exported data. Objective is to increase efficiency and reduce time costs by speeding up processes by an estimated 120%. Before automation, data parsing/processing efforts required a time allowance of ~1 hour. Following automation, processing time has been effectively reduced to ~30 seconds. More effort in progress to increase efficiency and reduce future time costs.

### SET UP 
I like to embed an control button into Sheet2 while keeping Sheet1 as the "Starting" page where the unfiltered/unprocessed exported data is placed. To embed an ActiveX button into a sheet, enable the 'Developer' Ribbon first. After that has been enabled, insert an ActiveX button. Right click the newly placed button, then go to 'Properties'. In the Properties screen, name the button 'Process_SubReleases' and the caption 'Process SubReleases' (or customize as you wish). Once you have done that, exit out then double click the newly embedded control button to bring up the Visual Basic IDE and insert the [code] (https://raw.githubusercontent.com/angelaCTO/XclVba/master/Process_SubRelases.vba).   

### NOTES

**Optimization** - Disable all automatic application events until all sheets have been processed. Counts will update automatically upon completion. Once script has completed, application settings will to its original state. Embedded macros will resume updating data files and dependencies following the reset

### PROCESS

Create the new workbook, macro-enabled. Save to a user-selected designated path and named according to specifications

	Dim fname As String, fpath As String

	' File named according to specifications
	fname = VBA.Format(DateSerial(Year(Date), Month(Date), Day(Date)), "mm-dd-yyyy") & "-CESrolls"

	' Bring up info prompt
	MsgBox ("Please Select A Destination Folder To Save New File To")

	' Let user select save destination
	With .FileDialog(msoFileDialogFolderPicker)
		.AllowMultiSelect = False
		.Show
		If .SelectedItems.Count <> 0 Then
			fpath = .SelectedItems(1) & "\" & fname & ".xlsm"
			'MsgBox (fpath)
			new_wb.SaveAs Filename:=fpath, FileFormat:=xlOpenXMLWorkbookMacroEnabled
		End If
	End With

VBA Runtime Error 1004 is most commonly generated when attempting to copy/cut-paste large amounts of data without intermittently saving and closing the current workbook. A hacky work around 'VBA Runtime Error 1004' is to intermittently close current workbooks and reopen them. However, this "fix" differs according to the amount of data being transferred and the size of your worksheets. In some instance, closing the application frequently may be the best way to resolve this pesky error.

        new_wb.Close SaveChanges:=True
        Set new_wb = Workbooks.Open(Filename:=fpath)

Now that the new workbook has been created, add in the new sheets and segregate data according to sub release type

	Dim s_sht As Worksheet, c_sht As Worksheet, e_sht As Worksheet, cd_sht As Worksheet

	With new_wb
		' Create the E-Roll page
		Set e_sht = .Sheets.Add(After:=.Sheets(.Sheets.Count))  'codename = sheet 2
		e_sht.Name = "ERolls"
			
		' Create the S-Roll page
		Set s_sht = .Sheets.Add(After:=.Sheets(.Sheets.Count))  'codename = sheet 3
		s_sht.Name = "SRolls"
			
		' Create the C-Roll page
		Set c_sht = .Sheets.Add(After:=.Sheets(.Sheets.Count))  'codename = sheet 4
		c_sht.Name = "CRolls"
			
		' Create the CD page
		Set cd_sht = .Sheets.Add(After:=.Sheets(.Sheets.Count)) 'codename = sheet 5
		cd_sht.Name = "CDRolls"
	End With

Copy in the exported headers for each roll sheet

	.Cells(1, 1).EntireRow.Copy
	e_sht.Paste Destination:=e_sht.Cells(1, 1).EntireRow
	.Cells(1, 1).EntireRow.Copy
	s_sht.Paste Destination:=s_sht.Cells(1, 1).EntireRow
	.Cells(1, 1).EntireRow.Copy
	c_sht.Paste Destination:=c_sht.Cells(1, 1).EntireRow
	.Cells(1, 1).EntireRow.Copy
	cd_sht.Paste Destination:=cd_sht.Cells(1, 1).EntireRow

After pasting in the original header from the exported NeoCQ, segregate records according to its sub-release type into corresponding roll sheets

	Do Until IsEmpty(.Cells(i, 1))
		' Record E Sub-releases, count committed records 
		If InStr(.Cells(i, 4), "E") <> 0 Then
			If InStr(.Cells(i, 4), "xx") <> 0 Then ex = ex + 1
			.Cells(i, 1).EntireRow.Copy
			e_sht.Paste Destination:=e_sht.Cells(ei, 1).EntireRow
			ei = ei + 1
			
		' Record S Sub-releases, count committed records 
		ElseIf InStr(.Cells(i, 4), "S") <> 0 Then
			If InStr(.Cells(i, 4), "xx") <> 0 Then sx = sx + 1
			.Cells(i, 1).EntireRow.Copy
			s_sht.Paste Destination:=s_sht.Cells(si, 1).EntireRow
			si = si + 1
			
		' Record CDs, count committed records 
		ElseIf InStr(.Cells(i, 4), "CD") <> 0 Then
			If InStr(.Cells(i, 4), "xx") <> 0 Then cdx = cdx + 1
			.Cells(i, 1).EntireRow.Copy
			cd_sht.Paste Destination:=cd_sht.Cells(cdi, 1).EntireRow
			cdi = cdi + 1
			
		' Record C Sub-releases, count committed records 
		Else
			If InStr(.Cells(i, 4), "xx") <> 0 Then cx = cx + 1
			.Cells(i, 1).EntireRow.Copy
			c_sht.Paste Destination:=c_sht.Cells(ci, 1).EntireRow
			ci = ci + 1
		End If
		i = i + 1
	Loop

Once we have all the records placed in the correct roll sheets, make a total as well as committed count of each sub release record

        With new_wb.Sheets("Sheet1")
            Dim e_counts As String
            e_counts = "Total = " & (ei - 2) & " Committed = " & ((ei - 2) - ex)
            .Range("A1") = "EROLL COUNTS:"
            .Range("A2") = e_counts
        
            Dim s_counts As String
            s_counts = "Total = " & (si - 2) & " Committed = " & ((si - 2) - sx)
            .Range("A4") = "SROLL COUNTS:"
            .Range("A5") = s_counts
        
            Dim c_counts As String
            c_counts = "Total = " & (ci - 2) & " Committed = " & ((ci - 2) - cx)
            .Range("A7") = "CROLL COUNTS:"
            .Range("A8") = c_counts
        
            Dim cd_counts As String
            cd_counts = "Total = " & (cdi - 2) & " Committed = " & ((cdi - 2) - cdx)
            .Range("A10") = "CD COUNTS:"
            .Range("A11") = cd_counts
        End With

To disable annoying clipboard prompt

    .CutCopyMode = False

Finally return application to its original state, resetting configurations altered in order to optimize initial run

### Further Information
To review the script in full, please revisit [CMGMT_Tracker] (https://github.com/angelaCTO/CMGMT_Tracker) repository in the CMGT Folder (Coming Soon). More information can be found here regarding the [Excel-VBA Object Model] (https://msdn.microsoft.com/en-us/library/office/ff194068.aspx) which I definitely recommend looking through. 

I welcome all suggestions, comments, and advice relating to improvement methods. You can contact me via PM or email (listed) 
