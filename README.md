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

- The overall attrition rate is 16.12% (237 of 1,470 employees left).
- **Sales Department** has the highest departmental attrition at **20.63%**. Among individual job roles, **Sales Representatives** have the highest attrition at **39.76%**.
- Employees working **overtime** left at **30.53%**, compared with **10.44%** for those who did not.
- Attrition is highest in the **0–2 years tenure band** at **29.82%**.
- Employees aged **18–25** show the highest age-group attrition at **35.77%**. The **Low Salary** band also has a high attrition rate of **28.61%**.

## Recommendations

1. Review overtime policies, especially in departments and roles with high attrition, to reduce employee burnout.
2. Introduce retention check-ins, mentoring and career development programmes for employees in their first **2 years**.
3. Investigate compensation, job satisfaction and career growth opportunities for **Sales Representatives**, who have the highest role-based attrition at **39.76%**.

## Screenshots

### Macro Buttons
![Macro buttons](HR-Attrition-Analytics-Excel/Screenshots/08-macro-buttons.png)

### VBA Macros
![VBA macros](HR-Attrition-Analytics-Excel/Screenshots/07-vba-macro-code.png)

### Attrition by department
![Attrition by department](HR-Attrition-Analytics-Excel/Screenshots/01-attrition-by-department.png)

### Attrition by overtime
![Attrition by overtime](HR-Attrition-Analytics-Excel/Screenshots/05-attrition-by-overtime.png)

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
https://www.linkedin.com/in/simran-kumari-singh-029n02y | https://github.com/Simran29-hue | simrank.singh82@gmail.com / umanshi29@gmail.com
