# HR-Attrition-Analytics-Excel
Excel-based analysis of employee attrition to find which groups of employees leave the most and what drives it.

## Business Problem

Employee attrition is costly: it raises hiring and training expenses and disrupts teams. This project answers three questions for an HR team:
1. What is the overall attrition rate?
2. Which departments, roles and employee groups have the highest attrition?
3. Which factors (overtime, tenure, age, satisfaction, etc.) are linked to people leaving?

## Dataset

- **Source:** IBM HR Analytics Employee Attrition & Performance dataset ([Kaggle link])
- **Size:** 1,470 employees, [35] columns
- **Key fields:** Attrition, Department, JobRole, OverTime, YearsAtCompany, Age, MonthlyIncome, JobSatisfaction

## Tools Used

- **Excel:** data cleaning, pivot tables, conditional formatting
- **Power Query:** data transformation
- **Power Pivot (DAX):** 6 measures
- **VBA:** 3 macros to automate recurring reporting steps

## Approach

1. **Data cleaning (Power Query):** checked for duplicates and missing values, fixed data types, and removed columns that carried no information.
2. **Feature engineering:** created 5 derived columns: [Age Band, Tenure Band, Income Band, ...].
3. **Data modeling:** loaded the cleaned data into Power Pivot and wrote 9 DAX measures, including [Attrition Rate, Attrition Count, Average Monthly Income, ...].
4. **Analysis:** built 6 pivot tables to compare attrition across departments, job roles, tenure, overtime and age.
5. **Automation:** wrote 3 VBA macros to [refresh pivots, apply formatting, ...].

## Key Findings

- The overall attrition rate is **[X]%** ([X] of 1,470 employees left).
- **[Department/Role]** has the highest attrition at **[X]%**.
- Employees working **overtime** left at **[X]%**, compared with **[X]%** for those who did not.
- Attrition is highest in the **[X]-year tenure band** at **[X]%**.
- **[Age group / income band]** shows the highest risk at **[X]%**.

## Recommendations

1. [Example: Review overtime policies for the roles with the highest attrition.]
2. [Example: Add retention check-ins for employees in their first X years.]
3. [Example: Look at pay and satisfaction in the highest-attrition role.]

## Screenshots

### Macro Buttons
![Macro buttons](https://github.com/Simran29-hue/HR-Attrition-Analytics-Excel/tree/main/HR-Attrition-Analytics-Excel/screenshots/[08-macro-buttons.png](https://github.com/Simran29-hue/HR-Attrition-Analytics-Excel/blob/main/HR-Attrition-Analytics-Excel/Screenshots/08-macro-buttons.png))

### VBA Macros
![VBA macros](https://github.com/Simran29-hue/HR-Attrition-Analytics-Excel/tree/main/screenshots/[07-vba-macro-code.png](https://github.com/Simran29-hue/HR-Attrition-Analytics-Excel/blob/main/HR-Attrition-Analytics-Excel/Screenshots/07-vba-macro-code.png))

### Attrition by department
![Attrition by department](screenshots/01-attrition-by-department.png)

### Attrition by overtime
![Attrition by overtime](screenshots/05-attrition-by-overtime.png)

[Add one image line for each remaining screenshot.]

## Repository Structure

- `HR-Attrition-Analysis.xlsm`: final workbook with pivots and macros
- `screenshots/`: images of key steps and results
- `vba-macros/`: exported VBA code (.bas files)
- `README.md`: project documentation

## How to Use

1. Download the `.xlsm` file.
2. Open it in Excel and click **Enable Content** so the macros can run.
3. Use the [button/sheet name] to run the macros and refresh the pivots.

## Skills Demonstrated

Data cleaning • Power Query • Pivot tables • DAX • VBA automation • Business insight writing

## Next Steps

- Build an interactive Power BI dashboard from this analysis.

## Author

**Simran Kumari Singh**
[LinkedIn link] | [GitHub profile link] | simrank.singh82@gmail.com
