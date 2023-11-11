The task at hand begins with finding the lowest row on any given Excel file. We'll eventually program this to load files from a designated location. Before we get into more involved process, we need to resolve one simple question first...
\

_What is the lowest row in any given data set?_

If a doc has 1000 rows, the program should output 1000. If there's 56,374 rows, that should be output. 
\ 
Simple? Right? Let's find out. 

### Create a File
\
Let's build a test file. It doesn't need to have anything special in it. Remember, this step is just finding the lowest row in a document. 
\
Open Excel workbook and populate column A with some number of records. I simply populated column A with 1-20 in the corresponding rows. 
\
<img src="https://github.com/tholmberg/VBA_SandBox/assets/3209466/81c904b7-211f-4902-9890-11fad0676bb6" width="600" height="300">
\

### Enter the VBA code
My favorite example of this code came from this webpage - https://www.excelcampus.com/vba/find-last-row-column-cell/
\
It's very straight forward, but also very flexible. This code will look for the first non-blank cell while working across and down the entire range of data in a file. 
\
![image](https://github.com/tholmberg/VBA_SandBox/assets/3209466/abfefd37-92cf-4f33-8897-027e1e0521ef)

### Let's Test our code!

Press the play button in the VBA editor to run the code against our file we started earlier. 
\
Below is a sample of data that I used to test.

![image](https://github.com/tholmberg/VBA_SandBox/assets/3209466/ccf6bb33-9be3-41db-870d-cb4254c44aaa)

For the win!

![image](https://github.com/tholmberg/VBA_SandBox/assets/3209466/59dcf371-0077-45ae-b83a-8d6f3845e778)
