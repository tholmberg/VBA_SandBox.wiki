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
#### Important: You need to _Create A Table with your data_
\
This will be slightly more involved when you move to a wide range of data, but for now, just work with our first column. 
\
1. Select the column
2. Select > _Insert_ from the menu
3. Select > _Table_ from the options within the "Tables" section. 
<img src="https://github.com/tholmberg/VBA_SandBox/assets/3209466/b5f1a22c-9370-4c3c-a663-ee6e81891d7c" width="600" height="300">
\

![image](https://github.com/tholmberg/VBA_SandBox/assets/3209466/e635568e-84ca-4e26-aac1-1ccf84a90dd8)

\

![image](https://github.com/tholmberg/VBA_SandBox/assets/3209466/5c9ae701-77da-49e0-ad66-89f37be7374d)

\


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
Code without comments
\
Sub Find_Last_Row()
\
Dim tblInv As ListObject
\
Set tblInv = wsInv.ListObjects("InvoiceTable")
\
Dim lrow As Long
\
lrow = tblInv.Range.Rows.Count
\
lrow = tblInv.Range.Rows(tblInv.Range.Rows.Count).Row
\
End Sub
\
Let's begin to customize that test code to our data.
\
I'm not using any special names, so the example calls for the wrong _table name_. Let's redirect that connection to a basic sheet called "Sheet1" like most basic Excel files will begin with. When you use this for your actual data, you will name this appropriately to your data. 
\
<img src="https://github.com/tholmberg/VBA_SandBox/assets/3209466/4836e59f-fd8f-42a5-b74f-acf2d5e134c9" width="600" height="300">
\
Let's test it! 

![image](https://github.com/tholmberg/VBA_SandBox/assets/3209466/d37a8058-4ecf-425c-9ec0-a758b68802ba)


\\
https://www.wallstreetmojo.com/vba-last-row/#h-how-to-find-last-used-row-in-the-column


