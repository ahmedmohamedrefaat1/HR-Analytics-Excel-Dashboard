# Power Query (M) & DAX Reference Guide

## 1. Existing Power Query Definition (Audited from `customXml/item25.xml`)

During the technical audit, we inspected the embedded Power Query `Section1.m` inside `HR_Analytics_Dashboard.xlsx`. The original workbook queries referenced local desktop file paths (`File.Contents("C:\Users\...\Downloads\Employees.xlsx")`), which prevents refreshing the workbook on other machines.

## 2. Recommended Self-Contained Power Query M Script

Because all 689 records are already embedded in the workbook's `Data` worksheet as the structured Excel Table `EmpTable` (`A1:O690`), you can make the workbook **100% self-contained and portable** by replacing the `Employees` query in **Excel -> Data -> Queries & Connections -> Advanced Editor** with:

```powerquery
let
    Source = Excel.CurrentWorkbook(){[Name="EmpTable"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(
        Source,
        {
            {"No", Int64.Type},
            {"First Name", type text},
            {"Last Name", type text},
            {"Gender", type text},
            {"Start Date", type date},
            {"Years", Int64.Type},
            {"Department", type text},
            {"Country", type text},
            {"Center", type text},
            {"Monthly Salary", Int64.Type},
            {"Annual Salary", Int64.Type},
            {"Job Rate", type number},
            {"Sick Leaves", Int64.Type},
            {"Unpaid Leaves", Int64.Type},
            {"Overtime Hours", Int64.Type}
        }
    ),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type", {"No"})
in
    #"Removed Columns"
```

After saving this change in Desktop Excel, clicking **Data -> Refresh All** will refresh the entire Power Pivot Data Model directly from the workbook's own `Data` sheet with zero external file dependencies.

---

## 3. Reference DAX Definitions (Power Pivot Data Model)

### Verified Calculated Columns
```dax
Experience Level =
SWITCH(
    TRUE(),
    Employees[Years] <= 5, "Junior",
    Employees[Years] <= 7, "Mid-level",
    "Senior"
)

Job Performance =
SWITCH(
    TRUE(),
    Employees[Job Rate] >= 4.5, "Excellent",
    Employees[Job Rate] = 3, "Good",
    Employees[Job Rate] = 2, "Medium",
    "Poor"
)

Total Leaves =
Employees[Sick Leaves] + Employees[Unpaid Leaves]

Commitment Level =
SWITCH(
    TRUE(),
    Employees[Total Leaves] <= 2, "Excellent",
    Employees[Total Leaves] <= 5, "Good",
    Employees[Total Leaves] <= 8, "Low",
    "Poor"
)
```

> **Desktop Excel Polish Note:** In the original Power Pivot binary model, `"Good "`, `"Low "`, and `"Poor "` in `Commitment Level` contain a trailing space. Updating the calculated column in Desktop Excel Power Pivot with the trimmed strings above removes those trailing spaces cleanly.

### Core DAX Measures
```dax
Total Employees = COUNTROWS(Employees)

Average Monthly Salary = AVERAGE(Employees[Monthly Salary])

Average Job Rate = AVERAGE(Employees[Job Rate])

Total Overtime Hours = SUM(Employees[Overtime Hours])

Average Overtime per Employee =
DIVIDE([Total Overtime Hours], [Total Employees], 0)

High Performer =
DIVIDE(
    CALCULATE(COUNTROWS(Employees), Employees[Job Performance] = "Excellent"),
    [Total Employees],
    0
)

Underpaid Employees =
CALCULATE(
    COUNTROWS(Employees),
    Employees[Compensation Alignment] = "Underpaid"
)
```
