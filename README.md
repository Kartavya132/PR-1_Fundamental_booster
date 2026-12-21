<h1 align="center">📊 Excel Fundamental Booster</h1>

<p align="center">
  <img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=600&size=20&duration=2400&pause=900&color=22C55E&center=true&vCenter=true&width=540&lines=01+%2F+Calculate+a+student%27s+grade;02+%2F+Find+the+sales+that+earn+a+discount;03+%2F+Turn+an+employee+ID+into+a+record" alt="Three Excel challenges: calculate a grade, apply a sales discount, and find an employee by ID." />
</p>

<p align="center">
  <strong>3 worksheets</strong> · <strong>18 Excel functions</strong> · <strong>3 formula challenges</strong>
</p>

Change one mark, one discount rate, or one employee ID and watch the result update. This workbook explores how Excel turns individual records into grades, sales summaries, and employee lookups.

<p align="center">
  <a href="#students">🎓 Students</a> ·
  <a href="#sales">🛒 Sales</a> ·
  <a href="#employees">👥 Employees</a> ·
  <a href="#challenges">🎮 Try the challenges</a>
</p>

## 🗺️ Inside the workbook

```mermaid
flowchart LR
    A["🎓 Subject marks"] --> B["Total and percentage"] --> C["Grade"]
    D["🛒 Region and amount"] --> E{"Discount applies?"}
    E -->|Yes| F["Discounted amount"]
    E -->|No| G["Original amount"]
    H["👥 Employee ID"] --> I["Find matching row"] --> J["Employee details"]

    classDef student fill:#dcfce7,stroke:#16a34a,color:#14532d
    classDef sales fill:#fef3c7,stroke:#d97706,color:#78350f
    classDef employee fill:#dbeafe,stroke:#2563eb,color:#1e3a8a
    class A,B,C student
    class D,E,F,G sales
    class H,I,J employee
```

## ⚙️ Make the formulas grow with your data

The workbook uses cell ranges. To try the table-based formulas in this guide, select each dataset, press **Ctrl + T**, check **My table has headers**, and set its name under **Table Design**.

| Worksheet | Select | Table name |
| --- | --- | --- |
| 🎓 Student data | `A1:J21` | `Students` |
| 🛒 Sales Data | `A1:H21` | `Sales` |
| 👥 Employee Data | `A1:E21` | `Employees` |

A reference such as `Students[Math]` includes the whole Math column as the table grows. Inside a table, `[@Math]` means the Math mark on the current row. Keep summaries and lookup exercises outside the tables, with room for results to expand.

<a id="students"></a>

## 🎓 Student data

Three subjects contribute **300 possible marks**. The grade formula checks thresholds from highest to lowest. Exactly **85%** earns **B** because the A threshold is **greater than 85%**.

| Function | What it does here | Example |
| --- | --- | --- |
| `SUM` | Adds the three subject marks | `=SUM([@[Math]:[English]])` |
| `IF` | Assigns A, B, C, D, or Fail | `=IF([@Percentage]>85%,"A",IF([@Percentage]>75%,"B",IF([@Percentage]>60%,"C",IF([@Percentage]>40%,"D","Fail"))))` |
| `AND` | Checks whether Math and Science both exceed 80 | `=AND([@Math]>80,[@Science]>80)` |
| `COUNTIF` | Counts students scoring above 60% overall | `=COUNTIF(Students[Percentage],">60%")` |
| `AVERAGEIF` | Averages the percentages above 60% | `=AVERAGEIF(Students[Percentage],">60%")` |
| `FILTER` | Displays all records above 80% | `=FILTER(Students,Students[Percentage]>80%,"No matches")` |
| `VLOOKUP` | Finds the name for the student ID in `H28` | `=VLOOKUP(H28,Students,2,FALSE)` |

Calculate the **Percentage** column with `=[@[Total Marks]]/300` and apply Percentage formatting.

<details>
<summary><strong>🔤 Open the name-formatting lab · 4 more functions</strong></summary>

The full name goes in `L3`. The workbook has the uppercase and lowercase formulas under opposite headers. These examples match the header labels.

| Output | Formula | Try it with `Alex Morgan` |
| --- | --- | --- |
| First name · `M3` | `=LEFT(L3,FIND(" ",L3&" ")-1)` | `Alex` |
| Lower case · `N3` | `=LOWER(L3)` | `alex morgan` |
| Upper case · `O3` | `=UPPER(L3)` | `ALEX MORGAN` |

`FIND` locates the first space and `LEFT` takes the characters before it. Appending a space inside `FIND` also makes a single name such as `Alex` work.

</details>

<a id="sales"></a>

## 🛒 Sales Data

A sale earns the discount when its region is **North** or its original amount is **greater than 10,000**. Cell `E2` holds the discount rate, initially **10%**.

| Function | What it does here | Example |
| --- | --- | --- |
| `IF` + `OR` | Applies one discount when either condition is true | `=IF(OR([@Region]="North",[@Amount]>10000),[@Amount]*(1-$E$2),[@Amount])` |
| `SUMIFS` | Totals South-region Keyboard sales after discounts | `=SUMIFS(Sales[Total Amount],Sales[Region],"South",Sales[Product],"Keyboard")` |
| `VLOOKUP` | Returns the product for the sales ID in `A23` | `=VLOOKUP(A23,Sales,2,FALSE)` |
| `XLOOKUP` | Returns the first salesperson matching the total in `B29` | `=XLOOKUP(B29,Sales[Total Amount],Sales[Salesperson],"Amount not found")` |
| `XMATCH` | Finds the first position of the product entered in `A32` | `=XMATCH(A32,Sales[Product],0)` |

<details>
<summary><strong>🎛️ Turn the sales summary into a two-input dashboard</strong></summary>

Pick two empty cells outside the table. Enter `South` in one and `Keyboard` in the other. Use Excel’s Name Box to name them `SelectedRegion` and `SelectedProduct`. Put this formula in a third cell:

```excel
=SUMIFS(Sales[Total Amount],Sales[Region],SelectedRegion,Sales[Product],SelectedProduct)
```

Switch `South` to `North` to compare sales of the same product across regions. For clickable selectors, use **Data → Data Validation → List** on the two input cells.

</details>

<a id="employees"></a>

## 👥 Employee Data

Enter an employee ID in `A23` to look up the matching record. The workbook demonstrates three ways to choose what comes back.

| Function | What it does here | Example |
| --- | --- | --- |
| `XLOOKUP` | Returns the employee’s department | `=XLOOKUP(A23,Employees[Employee ID],Employees[Department],"ID not found")` |
| `INDEX` + `MATCH` | Finds the ID’s row position, then reads its department | `=INDEX(Employees[Department],MATCH(A23,Employees[Employee ID],0))` |
| `INDIRECT` | Turns a reference typed in `A27` into the lookup column | With `Employees[Employee ID]` in `A27`, use `=XLOOKUP(A23,INDIRECT(A27),Employees[Name],"ID not found")` |

<details>
<summary><strong>✨ Reveal the one-formula employee card</strong></summary>

Add three headers in an empty area outside the table: **Department**, **Salary**, and **Joining Date**. Under the first header, enter:

```excel
=XLOOKUP(A23,Employees[Employee ID],Employees[[Department]:[Joining Date]],"ID not found")
```

Leave the next two cells to the right empty so the result can fill all three columns. Format the last column as a date. Change the ID in `A23` to switch the displayed record.

</details>

<a id="challenges"></a>

## 🎮 Predict the result

**Round 1 · The grade boundary**  
A student scores 85 in Math, 85 in Science, and 85 in English. What grade do they earn? What happens if English increases to 86?

<details>
<summary>🎓 Reveal the grade</summary>

**B → A.** The first total is 255/300, exactly 85%. One extra mark makes it 256/300, about 85.33%, which passes the A threshold.

</details>

**Round 2 · The discount boundary**  
Two sales are worth exactly 10,000 each. One is in North and one is in South. With the rate set to 10%, what amount does each customer pay?

<details>
<summary>🛒 Reveal the amounts</summary>

**North pays 9,000. South pays 10,000.** North qualifies through its region. The South sale would need to exceed 10,000 to qualify through its amount.

</details>

**Round 3 · The repeated product**  
Suppose the first three products in `Sales[Product]` are Mouse, Keyboard, and Keyboard. What does `=XMATCH("Keyboard",Sales[Product],0)` return?

<details>
<summary>🔎 Reveal the position</summary>

**2.** The first Keyboard is the second entry in the table column. `XMATCH` returns that relative position, even when the worksheet header occupies row 1.

</details>
