Employee Salary & Performance Analysis:

Core Excel Formulas – Practical Project
- Software: Microsoft Excel
- Project Level: Beginner
- Project Type: Data Analysis
- Objective: Analyze employee salaries, attendance, performance, bonuses and eligibility using Excel formulas.

-------------------------------------------------------------------------------------
Step 1: Create Employee Dataset:

Open Microsoft Excel and select Blank Workbook.
Enter the following column headings in Row 1.

Cell	Column Heading
A1	Employee ID
B1	Employee Name
C1	Department
D1	Basic Salary
E1	HRA
F1	Attendance
G1	Performance
H1	Total Salary
I1	Bonus
J1	Final Salary
K1	Status

Copy the following sample data and paste it into cell A2.

-------------------------------------------------------------------------------------

Step 2: Formula Basics – Relative and Absolute References:

A. Relative Reference:

A relative reference changes automatically when a formula is copied to another cell.

Example:
=D2+E2

When dragged down:

- H2 → =D2+E2
- H3 → =D3+E3
- H4 → =D4+E4

B. Absolute Reference:

An absolute reference remains fixed when copying a formula.
Enter the Bonus Rate 10% in cell R2.

Example:
=D2*$R$2

The $ symbol locks the cell reference.

-------------------------------------------------------------------------------------
Step 3: Basic Excel Formulas:

Create a Summary section in columns M and N.
Formula Name	Excel Formula

SUM	=SUM(D2:D11)

AVERAGE	=AVERAGE(D2:D11)

MIN	=MIN(D2:D11)

MAX	=MAX(D2:D11)

COUNT	=COUNT(D2:D11)

Expected Results:

Calculation	Result
Total Basic Salary	₹3,22,000
Average Salary	₹32,200
Minimum Salary	₹22,000
Maximum Salary	₹45,000
Employee Count	10

-------------------------------------------------------------------------------------
step 4: IF, Nested IF and IFS Functions:

A. IF Function Check employee attendance eligibility.:

In K2:

=IF(F2>=22,"Eligible","Not Eligible")
- Attendance 22 or above → Eligible
- Attendance below 22 → Not Eligible

B. Nested IF Function:

Calculate employee bonuses based on performance.
Enter:
- R2 = 10%
- R3 = 5%

In I2:

=IF(G2="Excellent",D2*$R$2,IF(G2="Good",D2*$R$3,0))
- Excellent → 10% Bonus
- Good → 5% Bonus
- Average → No Bonus

C. IFS Function:

Assign performance grades.

In L1, enter Performance Grade.
In L2:
=IFS(G2="Excellent","A",G2="Good","B",G2="Average","C",TRUE,"Other")
- Excellent → A
- Good → B
- Average → C

-------------------------------------------------------------------------------------
step 5: AND, OR and IFERROR Functions:

A. AND Function:

Check whether an employee satisfies both conditions.
=IF(AND(F2>=22,D2>=25000),"Qualified","Not Qualified")

Conditions:
- Attendance must be 22 or above.
- Basic Salary must be ₹25,000 or above.

B. OR Function:

Check whether at least one condition is satisfied.
=IF(OR(F2<20,G2="Average"),"Review Required","Normal")

Conditions:

- Attendance below 20 OR
- Performance is Average.

C. IFERROR Function:

Handle formula errors and display a custom message.
=IFERROR(100/0,"Invalid Calculation")

Result: Invalid Calculation

-------------------------------------------------------------------------------------
Step 6: COUNTIF and COUNTIFS Functions:

A. COUNTIF:

Count employees based on one condition.
Count IT Department employees:
=COUNTIF(C2:C11,"IT")
Count Excellent performers:
=COUNTIF(G2:G11,"Excellent")

B. COUNTIFS:

Count employees based on multiple conditions.
Count employees in the IT Department with Excellent performance:
=COUNTIFS(C2:C11,"IT",G2:G11,"Excellent")

-------------------------------------------------------------------------------------
Step 7: SUMIF and SUMIFS Functions:

A. SUMIF:

Calculate total basic salary for employees in the IT Department.

=SUMIF(C2:C11,"IT",D2:D11)

B. SUMIFS:

Calculate total basic salary for IT employees with Excellent performance.

=SUMIFS(D2:D11,C2:C11,"IT",G2:G11,"Excellent")

-------------------------------------------------------------------------------------

Step 8: Calculate Total Salary and Final Salary:

A. Total Salary:

In H2:
=D2+E2

B. Final Salary:

In J2:
=H2+I2

Drag both formulas down to Row 11.

-------------------------------------------------------------------------------------







