# West Side High — Student Report Card System

## Run the application
1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Run: `pip install -r requirements.txt`
4. Run: `streamlit run app.py`
5. Your browser will open the application.

## Main features
- Upload an Excel workbook and select the Log of Marks worksheet.
- Map admission number, first name, surname, subject coursework and examination columns.
- Set class/grade and number in class manually in the sidebar.
- Set coursework/examination weighting (defaults to 40/60).
- Calculate subject totals, comments, student average, class average and class rank.
- Equal averages share the same rank.
- Enter behavioural ratings from 1 to 5 in the workbook.
- Download an individual PDF report card and a CSV class ranking.

## Mark calculation
The selected coursework and examination weights must add to 100%.
Each coursework and examination mark is treated as a mark out of 100:
`subject total = coursework mark × coursework weight + examination mark × examination weight`

## Comment scale
- 85–100: Excellent
- 75–84.99: Very Good
- 60–74.99: Good
- 50–59.99: Satisfactory
- 30–49.99: Below Average
- Below 30: Poor

## Excel import notes
The importer displays a preview and lets you select the header row and map columns.
For a subject, choose the Coursework column and Examination column. The application calculates the weighted subject total itself; it does not rely on pre-existing total columns in Excel.


## PDF report card layout
The PDF is generated in portrait Letter and follows the supplied report-card page: school header with crests, academic year/term, student details, marks table, remarks/signatures, behavioural assessment, profile key and important dates.

Print layout revision: compact A4 portrait layout, tighter spacing, embedded Times New Roman-compatible serif fonts, all 20 subjects and bottom behavioural sections arranged to fit on one page.

Page size: US Legal portrait (8.5 × 14 inches), not A4.


## Print page setup
The report card PDF uses US Letter portrait (8.5 × 11 inches). In the print dialog, select Letter, Portrait, and Fit to printable area. The CW / Exam / Total header has a taller second row so the weighting values (40, 60, 100) do not collide with the labels.


## Version 8 adjustments
- PDF page size is US Letter portrait (8.5 × 11 inches).
- The green/red 40, 60 and 100 weighting figures are removed from the marks subheading row.
- The overall student percentage is displayed in the Total column on the Percentage summary row.
