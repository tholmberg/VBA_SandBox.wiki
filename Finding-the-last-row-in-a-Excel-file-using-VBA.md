The task at hand begins with finding the lowest row on any given Excel file. We'll eventually program this to load files from a designated location. Before we get into more involved process, we need to resolve one simple question first...
\
#### _What is the lowest row in any given data set?_
\
If a doc has 1000 rows, the program should output 1000. If there's 56,374 rows, that should be output. 
\ 
Simple? Right? Let's find out. 
\
### Create a File
\
Let's build a test file. It doesn't need to have anything special in it. Remember, this step is just finding the lowest row in a document. 
\
Open Excel workbook and populate column A with some number of records. I simply populated column A with 1-20 in the corresponding rows. 
\
<img src="https://github.com/tholmberg/VBA_SandBox/assets/3209466/81c904b7-211f-4902-9890-11fad0676bb6" width="600" height="300">
\
Not all code must be written from scratch. We should give _Attribution_ when we use other people code. So this next step comes from
\
https://skillsandautomation.com/how-to/how-to-find-last-row-in-excel-vba-using-tables/
\
Let's test their example code against my 20 lines of data. 
\ 
Enter the code into your _Edit Window_
\
<img src="https://github.com/tholmberg/VBA_SandBox/assets/3209466/4898ca75-4a0a-486e-9343-326ea4b26aef" width="600" height="300">
\
`Sub Find_Last_Row()
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' Assign a variable to hold our table
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Dim tblInv As ListObject
Set tblInv = wsInv.ListObjects("InvoiceTable")

Dim lrow As Long
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' Find last row, if table header is in row 1 of worksheet
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
lrow = tblInv.Range.Rows.Count
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' Find last row, if table header is not in row 1 of worksheet
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
lrow = tblInv.Range.Rows(tblInv.Range.Rows.Count).Row
End Sub

`
