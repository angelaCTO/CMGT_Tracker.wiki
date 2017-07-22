### OBJECTIVE

VBA Scripts to automate managing burn downs and CR/WR statuses via NeoCQ exported data. Objective is to increase efficiency and reduce time costs by speeding up processes by an estimated 120%. Before automation, data parsing/processing efforts required a time allowance of ~1 hour. Following automation, processing time has been effectively reduced to something between 1 - 15 seconds depending on the number of records submitted. Effort in progress to increase efficiency and reduce future time costs.

### SET UP 

I like to embed an control button into Sheet2 while keeping Sheet1 as the "Starting" page where the unfiltered/unprocessed exported data is placed. To embed an ActiveX button into a sheet, enable the 'Developer' Ribbon first. After that has been enabled, insert an ActiveX button. Right click the newly placed button, then go to 'Properties'. In the Properties screen, name the button 'Process_CRs' and the caption 'Process CRs' (or customize as you wish). Once you have done that, exit out then double click the newly embedded control button to bring up the Visual Basic IDE and insert the [code] (https://github.com/angelaCTO/XclVba/blob/master/Process_CRs.vba).   

### NOTES

**Optimization** - Disable all automatic application events until all sheets have been processed. Counts will update automatically upon completion. Once script has completed, application settings will to its original state. Embedded macros will resume updating data files and dependencies following the reset

**Naming** - *Name* may not be the same as its *CodeName* which is immutable (recommended) as future revisions will not affect sheet name coding. The following naming correspondence is listed (applicable only for our own purposes). 

1st BP CRs: Sheet5  
2nd BP CRs: Sheet8  
3rd BP CRs: Sheet111  
4th BP CRs: Sheet14  

### PROCESS

Process BP CR selected sheets. Here, we iterate the procedure over the selected sheets in named order

	For Each bp_cr In Worksheets
		Select Case bp_cr.CodeName
			Case "Sheet5", "Sheet8", "Sheet111", "Sheet14"
			With bp_cr

Processes all BP CRs sheets by first iterating through records. Once a unique CR_ID has been found, ensure that it is of WR_Type (key) 'Solution'; else backtrack, remove all 'Non-Solutions' that have matching CR_IDs, then remove duplicate records by CR_ID criteria

	Do Until IsEmpty(.Cells(i, 1))
		cur_id = .Cells(i, 1)    
		cur_type = .Cells(i, 12)

Cells is a Range Object, which represents a cell, row, column, or a selection of cells containing one or more contiguous blocks of cells, or a 3-D range. The Cells property returns a Range object that represents all the cells on the named (using keyword With or the current active worksheet). Cells as used here is used as Cell(Row_Id, Col_Id) where Col_Id associates with the NeoCQ row header enumeration. So in the current case used here, 1 = CR_ID, 12 = WR_Type.
 
If key='Solution' found, backtrack to ascertain removal criteria satisfied

	If cur_type = "Solution" And i > 2 Then
	    j = i - 1
	    prev_id = .Cells(j, 1)
	    prev_type = .Cells(j, 12)

Backtrack to remove any "Non-Solutions" with matching CR_ID

	Do While (prev_id = cur_id And prev_type <> "Solution")
		.Rows(j).EntireRow.Delete
		j = j - 1
		prev_id = .Cells(j, 1)
		prev_type = .Cells(j, 12)
	Loop
     
After the first rounds of pre-processing each sheet, we remove duplicates by CR_ID criteria

	.Cells.RemoveDuplicates Columns:=Array(1) 

Here, Columns:=Array(1) associates with criteria to filter on, i.e CR_IDs, since CR_IDs corresponds with column header (A) or column 1.

### Further Information
To review the script in full, please revisit [CMGMT_Tracker] (https://github.com/angelaCTO/CMGMT_Tracker) repository in the CMGT Folder (Coming Soon). More information can be found here regarding the [Excel-VBA Object Model] (https://msdn.microsoft.com/en-us/library/office/ff194068.aspx) which I definitely recommend looking through. 

I welcome all suggestions, comments, and advice relating to improvement methods. You can contact me via PM or email (listed) 